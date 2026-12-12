Attribute VB_Name = "modSecurity"
Option Explicit

' ==============================================================================
'  ERZYSH SECURITY & PREMIUM LICENSING ENGINE
'  Provides hardware-bound licensing, cryptographic signature checking,
'  and developer auto-authentication exclusive to Rilaptra.
' ==============================================================================

Private Const OWNER_GIT_USER As String = "Rilaptra"
Private Const OWNER_EMAIL As String = "goodgamerizqi@gmail.com"
Private Const OWNER_MACHINE_GUID As String = "caf503d3-72f4-4d05-86c4-05e5a5a1c477"
Private Const OWNER_COMPUTER_NAME As String = "DESKTOP-9TT7DET"
Private Const OWNER_MASTER_KEY As String = "cihuyyy"
Private Const LICENSE_SALT As String = "ERZYSH_SECURE_SALT_9981"
Private Const LICENSE_TTL_SECONDS As Long = 86400

Private m_CachedHWID As String
Private m_CachedTier As String
Private m_IsPremiumCached As Boolean
Private m_IsOwnerCached As Boolean
Private m_IsOwnerChecked As Boolean
Private m_SecurityInitialized As Boolean
Private m_LicenseActivatedAt As Double

Private Function GetEpoch2020Seconds() As Double
    GetEpoch2020Seconds = CDbl(DateDiff("s", #1/1/2020#, Now))
End Function

Private Function IsLicenseExpired() As Boolean
    If Not m_IsPremiumCached Then
        IsLicenseExpired = False
        Exit Function
    End If
    Dim nowSec As Double
    nowSec = GetEpoch2020Seconds()
    IsLicenseExpired = (m_LicenseActivatedAt <= 0) Or ((nowSec - m_LicenseActivatedAt) >= CDbl(LICENSE_TTL_SECONDS)) Or (nowSec < m_LicenseActivatedAt)
End Function

Public Sub ClearSessionLicense()
    On Error Resume Next
    DeleteSetting "ErzyshVBA", "Security", "LicenseKey"
    DeleteSetting ERZYSH_APP_NAME, "Security", "LicenseKey"
    DeleteSetting "ErzyshVBA", "Security", "LicenseActivatedAt"
    DeleteSetting ERZYSH_APP_NAME, "Security", "LicenseActivatedAt"
    ClearSettingCache "Security", "LicenseKey"
    ClearSettingCache "Security", "LicenseActivatedAt"
    m_SecurityInitialized = False
    m_IsPremiumCached = False
    m_IsOwnerChecked = False
    m_IsOwnerCached = False
    m_LicenseActivatedAt = 0
    m_CachedTier = "COMMUNITY"
    On Error GoTo 0
End Sub

Public Sub InitSecurityContext()
    If m_SecurityInitialized Then Exit Sub
    
    Dim hwid As String
    hwid = GetLocalHWID()
    
    Dim savedKey As String
    savedKey = Trim$(GetSettingCached("Security", "LicenseKey", ""))
    If Len(savedKey) > 0 Then
        Dim activatedAt As Double, nowSec As Double
        activatedAt = Val(GetSettingCached("Security", "LicenseActivatedAt", "0"))
        nowSec = GetEpoch2020Seconds()
        If (activatedAt <= 0) Or ((nowSec - activatedAt) >= CDbl(LICENSE_TTL_SECONDS)) Or (nowSec < activatedAt) Then
            ClearSessionLicense
            savedKey = ""
        Else
            m_LicenseActivatedAt = activatedAt
        End If
    End If

    If savedKey = OWNER_MASTER_KEY Then
        m_CachedTier = "OWNER"
    ElseIf ValidateLicenseKey(hwid, savedKey) Then
        m_CachedTier = "PRO"
    Else
        m_CachedTier = "COMMUNITY"
    End If
    
    m_IsPremiumCached = (m_CachedTier = "OWNER" Or m_CachedTier = "PRO")
    m_SecurityInitialized = True
End Sub

Public Function GetLicenseTier() As String
    If (Not m_SecurityInitialized) Or IsLicenseExpired() Then
        m_SecurityInitialized = False
        InitSecurityContext
    End If
    GetLicenseTier = m_CachedTier
End Function

Public Function IsPremiumActive() As Boolean
    If (Not m_SecurityInitialized) Or IsLicenseExpired() Then
        m_SecurityInitialized = False
        InitSecurityContext
    End If
    IsPremiumActive = m_IsPremiumCached
End Function

Public Function CheckFeatureAccess(ByVal featureName As String) As Boolean
    ' Always allow account linking & web help in Community Edition
    Select Case featureName
        Case "btnErzyshAccount", "btnErzyshLogin", "btnErzyshManualToken", "btnErzyshLogout", "btnErzyshHelp"
            CheckFeatureAccess = True
            Exit Function
    End Select

    If IsPremiumActive() Then
        CheckFeatureAccess = True
        Exit Function
    End If

    Dim displayFeature As String
    Select Case featureName
        Case "btnErzyshPull": displayFeature = "Erzysh Cloud Pull Konteks"
        Case "btnErzyshInsertNote": displayFeature = "Erzysh Sisip Smart Notebook"
        Case "btnErzyshSaveNote": displayFeature = "Erzysh Simpan ke Smart Notebook"
        Case "btnErzyshAIDraft": displayFeature = "Erzysh AI Draft dari Note"
        Case Else: displayFeature = featureName
    End Select
    
    Dim hwid As String
    hwid = GetLocalHWID()
    
    MsgBox "FITUR PREMIUM TERKUNCI!" & vbCrLf & vbCrLf & _
           "Fitur: [" & displayFeature & "]" & vbCrLf & _
           "Add-in: " & ERZYSH_APP_NAME & " v" & ERZYSH_VERSION & vbCrLf & vbCrLf & _
           "Fitur ini eksklusif untuk Pemilik (Rilaptra) atau pengguna berlisensi Pro." & vbCrLf & _
           "Perangkat ini terdeteksi sebagai: COMMUNITY EDITION" & vbCrLf & vbCrLf & _
           "ID Perangkat Anda (HWID):" & vbCrLf & hwid & vbCrLf & vbCrLf & _
           "Untuk meminta lisensi, kirimkan HWID di atas ke:" & vbCrLf & _
           "Email: " & OWNER_EMAIL & vbCrLf & _
           "GitHub: https://github.com/Rilaptra", vbExclamation, "Erzysh Security Gate"
           
    CheckFeatureAccess = False
End Function

Public Function IsOwnerEnvironment() As Boolean
    If m_IsOwnerChecked Then
        IsOwnerEnvironment = m_IsOwnerCached
        Exit Function
    End If

    On Error Resume Next
    Dim isOwner As Boolean
    isOwner = False
    
    ' 1. Check Computer Name (instant, no COM/shell)
    Dim compName As String
    compName = UCase$(Trim$(Environ$("COMPUTERNAME")))
    If compName = OWNER_COMPUTER_NAME Then
        isOwner = True
        GoTo CacheOwnerResult
    End If
    
    ' 2. Check MachineGuid from Registry
    Dim wsh As Object
    Set wsh = CreateObject("WScript.Shell")
    Dim regGuid As String
    regGuid = wsh.RegRead("HKLM\SOFTWARE\Microsoft\Cryptography\MachineGuid")
    If LCase$(Trim$(regGuid)) = LCase$(OWNER_MACHINE_GUID) Then
        isOwner = True
        GoTo CacheOwnerResult
    End If
    
    ' 3. Check Git config file directly without spawning git.exe shell process
    If HasOwnerInGitConfig() Then
        isOwner = True
        GoTo CacheOwnerResult
    End If
    
    ' 4. Check if Master Key is saved in cached settings
    Dim savedKey As String
    savedKey = GetSettingCached("Security", "LicenseKey", "")
    If savedKey = OWNER_MASTER_KEY Then
        isOwner = True
    End If

CacheOwnerResult:
    m_IsOwnerCached = isOwner
    m_IsOwnerChecked = True
    IsOwnerEnvironment = isOwner
End Function

Private Function HasOwnerInGitConfig() As Boolean
    On Error Resume Next
    Dim gitCfgPath As String
    gitCfgPath = Environ$("USERPROFILE") & "\.gitconfig"
    If Len(Dir$(gitCfgPath)) = 0 Then
        Dim homeDir As String
        homeDir = Environ$("HOME")
        If Len(homeDir) > 0 Then
            gitCfgPath = homeDir & "\.gitconfig"
        End If
    End If
    If Len(Dir$(gitCfgPath)) = 0 Then Exit Function

    Dim fNum As Integer
    Dim lineStr As String
    Dim inUserSection As Boolean
    fNum = FreeFile
    Open gitCfgPath For Input As #fNum
    Do While Not EOF(fNum)
        Line Input #fNum, lineStr
        lineStr = Trim$(lineStr)
        If Left$(lineStr, 1) = "[" Then
            inUserSection = (LCase$(lineStr) = "[user]")
        ElseIf inUserSection Then
            If InStr(1, lineStr, "name", vbTextCompare) = 1 And InStr(1, lineStr, OWNER_GIT_USER, vbTextCompare) > 0 Then
                HasOwnerInGitConfig = True
                Exit Do
            End If
        End If
    Loop
    Close #fNum
End Function

Public Function GetLocalHWID() As String
    If Len(m_CachedHWID) > 0 Then
        GetLocalHWID = m_CachedHWID
        Exit Function
    End If
    
    On Error Resume Next
    Dim rawId As String
    Dim wsh As Object
    Set wsh = CreateObject("WScript.Shell")
    
    ' Read MachineGuid
    rawId = wsh.RegRead("HKLM\SOFTWARE\Microsoft\Cryptography\MachineGuid")
    
    If Len(Trim(rawId)) = 0 Then
        ' Fallback to Volume Serial
        Dim fso As Object, drv As Object
        Set fso = CreateObject("Scripting.FileSystemObject")
        Set drv = fso.GetDrive("C:")
        rawId = Hex(drv.SerialNumber)
    End If
    
    If Len(Trim(rawId)) = 0 Then
        rawId = Environ$("COMPUTERNAME") & "-" & Environ$("PROCESSOR_IDENTIFIER")
    End If
    
    m_CachedHWID = CleanHWID(rawId)
    GetLocalHWID = m_CachedHWID
End Function

Private Function CleanHWID(ByVal raw As String) As String
    Dim i As Long, ch As String, res As String
    raw = UCase$(Trim$(raw))
    For i = 1 To Len(raw)
        ch = Mid$(raw, i, 1)
        If (ch >= "0" And ch <= "9") Or (ch >= "A" And ch <= "Z") Then
            res = res & ch
        End If
    Next i
    If Len(res) > 16 Then res = Left$(res, 16)
    CleanHWID = res
End Function

Public Function GenerateLicenseKeyForHWID(ByVal targetHwid As String) As String
    Dim cleanId As String
    cleanId = CleanHWID(targetHwid)
    If Len(cleanId) = 0 Then cleanId = "UNKNOWN"
    
    Dim hashVal As String
    hashVal = SimpleCryptHash(cleanId & LICENSE_SALT)
    
    GenerateLicenseKeyForHWID = "ERZ-" & Left$(cleanId, 6) & "-" & Left$(hashVal, 8) & "-PRO"
End Function

Public Function ValidateLicenseKey(ByVal hwid As String, ByVal key As String) As Boolean
    If Trim$(key) = OWNER_MASTER_KEY Then
        ValidateLicenseKey = True
        Exit Function
    End If

    key = Trim$(UCase$(key))
    
    Dim expectedKey As String
    expectedKey = GenerateLicenseKeyForHWID(hwid)
    ValidateLicenseKey = (key = expectedKey)
End Function

' Simple fast hashing algorithm for VBA without external COM dependencies
Private Function SimpleCryptHash(ByVal str As String) As String
    Dim i As Long, h1 As Long, h2 As Long
    Dim cVal As Long
    Dim d1 As Double, d2 As Double
    h1 = 5381
    h2 = 1777
    
    For i = 1 To Len(str)
        cVal = Asc(Mid$(str, i, 1))
        d1 = CDbl(h1) * 33#
        h1 = (CLng(d1 - Int(d1 / 2147483648#) * 2147483648#) Xor cVal) And &H7FFFFFFF
        d2 = CDbl(h2) * 37#
        h2 = (CLng(d2 - Int(d2 / 2147483648#) * 2147483648#) Xor (cVal * 11)) And &H7FFFFFFF
    Next i
    
    SimpleCryptHash = Right$("00000000" & Hex$(h1), 8) & Right$("00000000" & Hex$(h2), 8)
End Function

' ==============================================================================
' UI / DIALOGS
' ==============================================================================
Sub TampilkanStatusLisensi()
    m_SecurityInitialized = False
    InitSecurityContext
    Dim tier As String
    tier = GetLicenseTier()
    
    Dim hwid As String
    hwid = GetLocalHWID()
    
    Dim validityInfo As String
    If tier = "OWNER" Or tier = "PRO" Then
        Dim remSec As Double, remHrs As Long, remMins As Long
        remSec = CDbl(LICENSE_TTL_SECONDS) - (GetEpoch2020Seconds() - m_LicenseActivatedAt)
        If remSec < 0 Then remSec = 0
        remHrs = Int(remSec / 3600)
        remMins = Int((remSec - (CDbl(remHrs) * 3600)) / 60)
        validityInfo = vbCrLf & "Sisa Masa Aktif: " & remHrs & " jam " & remMins & " menit (berlaku 24 jam)"
    End If

    Dim statusStr As String
    Select Case tier
        Case "OWNER"
            statusStr = "[OWNER/DEVELOPER] Rilaptra" & vbCrLf & _
                        "Akses: Penuh Tanpa Batas (Semua Fitur Pro & AI Copilot Terbuka)" & validityInfo
        Case "PRO"
            statusStr = "[PRO] LISENSI PRO AKTIF" & vbCrLf & _
                        "Akses: Penuh (Semua Fitur Pro & AI Copilot Terbuka)" & validityInfo
        Case Else
            statusStr = "[FREE] COMMUNITY EDITION" & vbCrLf & _
                        "Akses: Fitur Standar (Fitur AI Copilot & Auto-Updater terkunci)"
    End Select
    
    Dim msg As String
    msg = "========================================" & vbCrLf & _
          "     STATUS LISENSI & KEAMANAN ERZYSH   " & vbCrLf & _
          "========================================" & vbCrLf & vbCrLf & _
          "Status Anda: " & statusStr & vbCrLf & vbCrLf & _
          "Hardware ID (HWID): " & hwid & vbCrLf & _
          "Komputer: " & Environ$("COMPUTERNAME") & vbCrLf & _
          "Versi: " & ERZYSH_VERSION & vbCrLf & vbCrLf & _
          "Apakah Anda ingin memasukkan Kode Lisensi baru / Master Key?"
          
    If MsgBox(msg, vbQuestion + vbYesNo, "Status Lisensi Erzysh") = vbYes Then
        Dim inputKey As String
        inputKey = PromptMaskedLicenseKey(hwid)
        If Len(Trim$(inputKey)) > 0 Then
            inputKey = Trim$(inputKey)
            If inputKey = OWNER_MASTER_KEY Or ValidateLicenseKey(hwid, inputKey) Then
                SaveSettingCached "Security", "LicenseKey", inputKey
                SaveSettingCached "Security", "LicenseActivatedAt", CStr(CLng(GetEpoch2020Seconds()))
                m_SecurityInitialized = False
                m_IsOwnerChecked = False
                m_IsPremiumCached = False
                InitSecurityContext
                MsgBox "Selamat! Lisensi PRO berhasil diaktifkan untuk perangkat ini (berlaku selama 24 jam).", vbInformation, "Aktivasi Sukses"
            Else
                MsgBox "Kode Lisensi tidak cocok untuk HWID ini!", vbCritical, "Aktivasi Gagal"
            End If
        End If
    End If
End Sub

Private Function PromptMaskedLicenseKey(ByVal hwid As String) As String
    On Error GoTo FallbackInputBox

    Dim tempDir As String
    tempDir = Environ$("TEMP")
    If Len(tempDir) = 0 Then tempDir = Environ$("TMP")
    If Len(tempDir) = 0 Then GoTo FallbackInputBox

    Dim psPath As String, outPath As String
    psPath = tempDir & "\erzysh_key_prompt.ps1"
    outPath = tempDir & "\erzysh_key_out.txt"

    On Error Resume Next
    If Len(Dir$(outPath)) > 0 Then Kill outPath
    On Error GoTo FallbackInputBox

    Dim safeOut As String, safeHwid As String
    safeOut = Replace(outPath, "'", "''")
    safeHwid = Replace(hwid, "'", "''")

    Dim psCode As String
    psCode = "Add-Type -AssemblyName System.Windows.Forms" & vbCrLf & _
             "Add-Type -AssemblyName System.Drawing" & vbCrLf & _
             "[System.Windows.Forms.Application]::EnableVisualStyles()" & vbCrLf & _
             "$form = New-Object System.Windows.Forms.Form" & vbCrLf & _
             "$form.Text = 'Aktivasi Lisensi Erzysh'" & vbCrLf & _
             "$form.Size = New-Object System.Drawing.Size(420, 185)" & vbCrLf & _
             "$form.StartPosition = 'CenterScreen'" & vbCrLf & _
             "$form.FormBorderStyle = 'FixedDialog'" & vbCrLf & _
             "$form.MaximizeBox = $false" & vbCrLf & _
             "$form.MinimizeBox = $false" & vbCrLf & _
             "$form.TopMost = $true" & vbCrLf
    psCode = psCode & _
             "$label = New-Object System.Windows.Forms.Label" & vbCrLf & _
             "$label.Location = New-Object System.Drawing.Point(16, 14)" & vbCrLf & _
             "$label.Size = New-Object System.Drawing.Size(372, 38)" & vbCrLf & _
             "$label.Text = 'Masukkan Kode Lisensi Pro atau Master Key:' + [Environment]::NewLine + '(Untuk HWID: " & safeHwid & ")'" & vbCrLf & _
             "$form.Controls.Add($label)" & vbCrLf & _
             "$textBox = New-Object System.Windows.Forms.TextBox" & vbCrLf & _
             "$textBox.Location = New-Object System.Drawing.Point(16, 60)" & vbCrLf & _
             "$textBox.Size = New-Object System.Drawing.Size(372, 24)" & vbCrLf & _
             "$textBox.UseSystemPasswordChar = $true" & vbCrLf & _
             "$form.Controls.Add($textBox)" & vbCrLf
    psCode = psCode & _
             "$okBtn = New-Object System.Windows.Forms.Button" & vbCrLf & _
             "$okBtn.Location = New-Object System.Drawing.Point(224, 100)" & vbCrLf & _
             "$okBtn.Size = New-Object System.Drawing.Size(78, 28)" & vbCrLf & _
             "$okBtn.Text = 'OK'" & vbCrLf & _
             "$okBtn.DialogResult = [System.Windows.Forms.DialogResult]::OK" & vbCrLf & _
             "$form.AcceptButton = $okBtn" & vbCrLf & _
             "$form.Controls.Add($okBtn)" & vbCrLf & _
             "$cancelBtn = New-Object System.Windows.Forms.Button" & vbCrLf & _
             "$cancelBtn.Location = New-Object System.Drawing.Point(310, 100)" & vbCrLf & _
             "$cancelBtn.Size = New-Object System.Drawing.Size(78, 28)" & vbCrLf & _
             "$cancelBtn.Text = 'Batal'" & vbCrLf & _
             "$cancelBtn.DialogResult = [System.Windows.Forms.DialogResult]::Cancel" & vbCrLf & _
             "$form.CancelButton = $cancelBtn" & vbCrLf & _
             "$form.Controls.Add($cancelBtn)" & vbCrLf
    psCode = psCode & _
             "$form.Add_Shown({ $form.Activate(); $textBox.Focus() })" & vbCrLf & _
             "$res = $form.ShowDialog()" & vbCrLf & _
             "if ($res -eq [System.Windows.Forms.DialogResult]::OK) {" & vbCrLf & _
             "  $enc = New-Object System.Text.UTF8Encoding($false)" & vbCrLf & _
             "  [System.IO.File]::WriteAllText('" & safeOut & "', $textBox.Text, $enc)" & vbCrLf & _
             "  exit 0" & vbCrLf & _
             "}" & vbCrLf & _
             "exit 2"

    Dim fNum As Integer
    fNum = FreeFile
    Open psPath For Output As #fNum
    Print #fNum, psCode
    Close #fNum

    Dim wsh As Object, exitCode As Long
    Set wsh = CreateObject("WScript.Shell")
    exitCode = wsh.Run("powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & psPath & """", 0, True)

    On Error Resume Next
    If Len(Dir$(psPath)) > 0 Then Kill psPath
    On Error GoTo FallbackInputBox

    If exitCode = 2 Then
        PromptMaskedLicenseKey = ""
        Exit Function
    ElseIf exitCode <> 0 Then
        GoTo FallbackInputBox
    End If

    Dim resultKey As String
    resultKey = ""
    If Len(Dir$(outPath)) > 0 Then
        fNum = FreeFile
        Open outPath For Input As #fNum
        If Not EOF(fNum) Then Line Input #fNum, resultKey
        Close #fNum
        On Error Resume Next
        Kill outPath
        On Error GoTo FallbackInputBox
    End If

    PromptMaskedLicenseKey = resultKey
    Exit Function

FallbackInputBox:
    On Error Resume Next
    If Len(psPath) > 0 And Len(Dir$(psPath)) > 0 Then Kill psPath
    If Len(outPath) > 0 And Len(Dir$(outPath)) > 0 Then Kill outPath
    On Error GoTo 0
    PromptMaskedLicenseKey = InputBox("Masukkan Kode Lisensi Pro atau Master Key:" & vbCrLf & _
                                      "(Untuk HWID: " & hwid & ")", "Aktivasi Lisensi")
End Function

Sub ErzyshGenerateLicenseForUser()
    ' EXCLUSIVE TO RILAPTRA: Generates a license key for another machine
    If Not IsOwnerEnvironment() Then
        MsgBox "Fungsi Key Generator ini hanya dapat diakses oleh Pemilik (Rilaptra)!", vbCritical, "Akses Ditolak"
        Exit Sub
    End If
    
    Dim targetId As String
    targetId = InputBox("=== KEY GENERATOR (RILAPTRA DEV) ===" & vbCrLf & vbCrLf & _
                        "Masukkan HWID komputer target pengguna:", "Generate License Key")
    If Len(Trim$(targetId)) = 0 Then Exit Sub
    
    Dim generatedKey As String
    generatedKey = GenerateLicenseKeyForHWID(targetId)
    
    ' Copy to clipboard using MSForms data object or WScript Shell
    On Error Resume Next
    Dim clipboard As Object
    Set clipboard = CreateObject("htmlfile")
    clipboard.ParentWindow.ClipboardData.SetData "text", generatedKey
    On Error GoTo 0
    
    MsgBox "KUNCI LISENSI BERHASIL DIGENERATE!" & vbCrLf & vbCrLf & _
           "HWID Target : " & targetId & vbCrLf & _
           "License Key : " & generatedKey & vbCrLf & vbCrLf & _
           "(Kunci lisensi sudah otomatis disalin ke Clipboard)", vbInformation, "Keygen Selesai"
End Sub
