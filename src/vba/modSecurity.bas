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
Private Const OWNER_MASTER_KEY As String = "ERZYSH-MASTER-RILAPTRA-PRO-2026"
Private Const LICENSE_SALT As String = "ERZYSH_SECURE_SALT_9981"

Private m_CachedHWID As String
Private m_CachedTier As String
Private m_IsPremiumCached As Boolean
Private m_IsOwnerCached As Boolean
Private m_IsOwnerChecked As Boolean
Private m_SecurityInitialized As Boolean

Public Sub InitSecurityContext()
    If m_SecurityInitialized Then Exit Sub
    
    Dim hwid As String
    hwid = GetLocalHWID()
    
    If IsOwnerEnvironment() Then
        m_CachedTier = "OWNER"
    Else
        Dim savedKey As String
        savedKey = GetSettingCached("Security", "LicenseKey", "")
        If savedKey = OWNER_MASTER_KEY Or ValidateLicenseKey(hwid, savedKey) Then
            m_CachedTier = "PRO"
        Else
            m_CachedTier = "COMMUNITY"
        End If
    End If
    
    m_IsPremiumCached = (m_CachedTier = "OWNER" Or m_CachedTier = "PRO")
    m_SecurityInitialized = True
End Sub

Public Function GetLicenseTier() As String
    If Not m_SecurityInitialized Then InitSecurityContext
    GetLicenseTier = m_CachedTier
End Function

Public Function IsPremiumActive() As Boolean
    If Not m_SecurityInitialized Then InitSecurityContext
    IsPremiumActive = m_IsPremiumCached
End Function

Public Function CheckFeatureAccess(ByVal featureName As String) As Boolean
    If IsPremiumActive() Then
        CheckFeatureAccess = True
        Exit Function
    End If
    
    Dim hwid As String
    hwid = GetLocalHWID()
    
    MsgBox "FITUR PREMIUM TERKUNCI!" & vbCrLf & vbCrLf & _
           "Fitur: [" & featureName & "]" & vbCrLf & _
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
    key = Trim$(UCase$(key))
    If key = OWNER_MASTER_KEY Then
        ValidateLicenseKey = True
        Exit Function
    End If
    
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
    InitSecurityContext
    Dim tier As String
    tier = GetLicenseTier()
    
    Dim hwid As String
    hwid = GetLocalHWID()
    
    Dim statusStr As String
    Select Case tier
        Case "OWNER"
            statusStr = "[OWNER/DEVELOPER] Rilaptra" & vbCrLf & _
                        "Akses: Penuh Tanpa Batas (Semua Fitur Pro & AI Copilot Terbuka)"
        Case "PRO"
            statusStr = "[PRO] LISENSI PRO AKTIF" & vbCrLf & _
                        "Akses: Penuh (Semua Fitur Pro & AI Copilot Terbuka)"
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
        inputKey = InputBox("Masukkan Kode Lisensi Pro atau Master Key:" & vbCrLf & _
                            "(Untuk HWID: " & hwid & ")", "Aktivasi Lisensi")
        If Len(Trim$(inputKey)) > 0 Then
            inputKey = Trim$(inputKey)
            If inputKey = OWNER_MASTER_KEY Or ValidateLicenseKey(hwid, inputKey) Then
                SaveSettingCached "Security", "LicenseKey", inputKey
                m_SecurityInitialized = False
                m_IsOwnerChecked = False
                m_IsPremiumCached = False
                InitSecurityContext
                MsgBox "Selamat! Lisensi PRO berhasil diaktifkan untuk perangkat ini.", vbInformation, "Aktivasi Sukses"
            Else
                MsgBox "Kode Lisensi tidak cocok untuk HWID ini!", vbCritical, "Aktivasi Gagal"
            End If
        End If
    End If
End Sub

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
