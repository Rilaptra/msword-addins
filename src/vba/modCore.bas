Attribute VB_Name = "modCore"
Option Explicit

' ==============================================================================
'  ERZYSH VBA TOOLS - CORE SYSTEM & DISPATCHER ENGINE
'  Developer : Rilaptra (goodgamerizqi@gmail.com)
'  Repository: https://github.com/Rilaptra/msword-addins.git
' ==============================================================================

Public Const ERZYSH_APP_NAME As String = "Erzysh VBA Tools"
Public Const ERZYSH_VERSION As String = "1.0.0"
Public Const GITHUB_REPO_OWNER As String = "Rilaptra"
Public Const GITHUB_REPO_NAME As String = "msword-addins"

' Flags for internal execution state
Public isRepeatExecution As Boolean
Public isSilentExecution As Boolean

' ==============================================================================
' 1. AUTO-EXEC & LIFECYCLE HOOKS
' ==============================================================================
Sub AutoExec()
    ' Called automatically when Microsoft Word starts with this template in STARTUP
    On Error Resume Next
    
    ' Check owner identity and initialize security environment
    InitSecurityContext
    
    ' Auto-bind default hotkeys on Word startup (silently, no Normal.dotm dirty prompt)
    PasangHotkeySilent
    
    ' Record startup timestamp
    SaveSetting "ErzyshVBA", "System", "LastStartup", CStr(Now)
    
    ' Check if auto-check updates on startup is enabled
    Dim autoCheck As String
    autoCheck = GetSetting("ErzyshVBA", "General", "AutoCheckUpdate", "1")
    If autoCheck = "1" Then
        ' Perform silent check in background
        CekUpdateGitHubSilent
    End If
End Sub

Sub AutoOpen()
    ' Called when a document is opened
    On Error Resume Next
End Sub

' ==============================================================================
' 2. AUTO-REPEAT LAST MACRO ALA AUTOCAD (CTRL + SHIFT + R)
'    Menjalankan ulang macro terakhir secara instan tanpa pop-up prompt!
' ==============================================================================
Sub UlangiMacroTerakhir()
    Dim lastMacro As String
    lastMacro = GetSetting("ErzyshVBA", "General", "LastMacro", "")

    If Len(Trim$(lastMacro)) = 0 Then
        MsgBox "Belum ada riwayat macro yang dijalankan sebelumnya!", vbExclamation, "Repeat Macro (Ctrl+Shift+R)"
        Exit Sub
    End If

    ' Aktifkan flag bypass agar macro menggunakan preferensi terakhir tanpa prompt
    isRepeatExecution = True
    On Error GoTo ResetFlag

    Select Case lastMacro
        ' Templates
        Case "BuatTemplateSkripsiLengkap": BuatTemplateSkripsiLengkap
        Case "BuatCoverSkripsi": BuatCoverSkripsi
        Case "BuatHalamanPengesahan": BuatHalamanPengesahan
        Case "BuatDaftarIsiOtomatis": BuatDaftarIsiOtomatis
        
        ' Heading & Styles
        Case "FormatHeading1Bab": FormatHeading1Bab
        Case "FormatHeading2SubBab": FormatHeading2SubBab
        Case "FormatHeading3SubSubBab": FormatHeading3SubSubBab
        Case "StandarisasiSemuaStyleDokumen": StandarisasiSemuaStyleDokumen

        ' Tables
        Case "FormatTabelTeknik": FormatTabelTeknik
        Case "FormatTabelAPA": FormatTabelAPA
        Case "SetSpasiTabel15": SetSpasiTabel15
        Case "SetSpasiTabel10": SetSpasiTabel10
        Case "KunciBarisTabel": KunciBarisTabel
        Case "AutoFitTabelLebarHalaman": AutoFitTabelLebarHalaman
        Case "TambahZebraShadingTabel": TambahZebraShadingTabel
        
        ' Equations & LaTeX
        Case "FormatEquationTNR": FormatEquationTNR
        Case "ConvertLatexMarkdown": ConvertLatexMarkdown
        Case "NomoriPersamaanTepiKanan": NomoriPersamaanTepiKanan
        
        ' Typography & Margins
        Case "FormatIndentasiPintar": FormatIndentasiPintar
        Case "SetMarginSkripsiStandard": SetMarginSkripsiStandard
        Case "SetMarginStandard3333": SetMarginStandard3333
        Case "RapikanSpasiDanFormat": RapikanSpasiDanFormat
        Case "NonBreakingSpaceSatuanTeknik": NonBreakingSpaceSatuanTeknik
        
        ' Captions & Cross-ref
        Case "PasangCounterBab": PasangCounterBab
        Case "SisipCaptionGambar": SisipCaptionGambar
        Case "SisipCaptionTabel": SisipCaptionTabel
        Case "SisipCaptionPersamaan": SisipCaptionPersamaan
        Case "SisipCaptionSumber": SisipCaptionSumber
        Case "SisipCrossReferenceGambar": SisipCrossReferenceGambar
        Case "SisipCrossReferenceTabel": SisipCrossReferenceTabel
        Case "UpdateSemuaNomorDokumen": UpdateSemuaNomorDokumen
        
        ' AI Copilot
        Case "AICopilotPolesAkademik": AICopilotPolesAkademik
        Case "AICopilotTeksKeLatex": AICopilotTeksKeLatex
        Case "AICopilotTerjemahkanAbstrak": AICopilotTerjemahkanAbstrak
        Case "AICopilotPeriksaTataBahasa": AICopilotPeriksaTataBahasa
        Case "AICopilotGenerateAbstrak": AICopilotGenerateAbstrak
        
        ' System & Menu
        Case "ErzyshModMenu": ErzyshModMenu
        Case "HotkeyManager": HotkeyManager
        Case "CekUpdateGitHubManual": CekUpdateGitHubManual
        Case "TampilkanStatusLisensi": TampilkanStatusLisensi
        
        Case Else
            Application.Run lastMacro
    End Select

ResetFlag:
    isRepeatExecution = False
    If Err.Number <> 0 And Not isSilentExecution Then
        MsgBox "Gagal menjalankan ulang macro '" & lastMacro & "'." & vbCrLf & _
               "Error: " & Err.Description, vbExclamation, "Error Repeat Macro"
    End If
End Sub

Public Sub SetSilentMode(ByVal enableSilent As Boolean)
    isSilentExecution = enableSilent
    isRepeatExecution = enableSilent
End Sub

Public Sub CatatMacroTerakhir(ByVal namaMacro As String)
    On Error Resume Next
    SaveSetting "ErzyshVBA", "General", "LastMacro", namaMacro
    
    ' Push to recent history stack (max 5 items)
    Dim h1 As String, h2 As String, h3 As String, h4 As String
    h1 = GetSetting("ErzyshVBA", "General", "History1", "")
    h2 = GetSetting("ErzyshVBA", "General", "History2", "")
    h3 = GetSetting("ErzyshVBA", "General", "History3", "")
    h4 = GetSetting("ErzyshVBA", "General", "History4", "")
    
    If namaMacro <> h1 Then
        SaveSetting "ErzyshVBA", "General", "History5", h4
        SaveSetting "ErzyshVBA", "General", "History4", h3
        SaveSetting "ErzyshVBA", "General", "History3", h2
        SaveSetting "ErzyshVBA", "General", "History2", h1
        SaveSetting "ErzyshVBA", "General", "History1", namaMacro
    End If
End Sub

Public Function AmbilRiwayatMacro(ByVal index As Long) As String
    AmbilRiwayatMacro = GetSetting("ErzyshVBA", "General", "History" & CStr(index), "")
End Function

' ==============================================================================
' 3. NOTIFICATION & TOAST HELPER
' ==============================================================================
Public Sub NotifyUser(ByVal msg As String, Optional ByVal title As String = "Erzysh VBA Tools", Optional ByVal iconType As VbMsgBoxStyle = vbInformation)
    If Not isSilentExecution Then
        MsgBox msg, iconType, title
    End If
End Sub
