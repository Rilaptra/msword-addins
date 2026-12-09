Attribute VB_Name = "modCore"
Option Explicit

' ==============================================================================
'  ERZYSH VBA TOOLS - CORE SYSTEM & DISPATCHER ENGINE
'  Developer : Rilaptra (goodgamerizqi@gmail.com)
'  Repository: https://github.com/Rilaptra/msword-addins.git
' ==============================================================================

Public Const ERZYSH_APP_NAME As String = "Erzysh VBA Tools"
Public Const ERZYSH_VERSION As String = "1.0.1"
Public Const GITHUB_REPO_OWNER As String = "Rilaptra"
Public Const GITHUB_REPO_NAME As String = "msword-addins"

' Flags for internal execution state
Public isRepeatExecution As Boolean
Public isSilentExecution As Boolean
Public isBatchRepeatExecution As Boolean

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

    JalankanMacroByName lastMacro

ResetFlag:
    isRepeatExecution = False
    If Err.Number <> 0 And Not isSilentExecution Then
        MsgBox "Gagal menjalankan ulang macro '" & lastMacro & "'." & vbCrLf & _
               "Error: " & Err.Description, vbExclamation, "Error Repeat Macro"
    End If
End Sub

Private Sub JalankanMacroByName(ByVal macroName As String)
    Select Case macroName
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
        Case "UbahWarnaHeaderTabel": UbahWarnaHeaderTabel
        Case "SimpanPresetTabel": SimpanPresetTabel
        Case "TerapkanPresetTabel": TerapkanPresetTabel
        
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
            Application.Run macroName
    End Select
End Sub

Public Sub UlangiMacroBatch()
    If Documents.Count = 0 Then Exit Sub

    Dim lastMacro As String
    lastMacro = GetSetting("ErzyshVBA", "General", "LastMacro", "")
    If Len(Trim$(lastMacro)) = 0 Then
        MsgBox "Belum ada riwayat macro yang dijalankan sebelumnya!", vbExclamation, "Repeat Macro Batch (Ctrl+Shift+B)"
        Exit Sub
    End If

    Dim curPage As Long
    Dim totalPages As Long
    curPage = Selection.Information(wdActiveEndPageNumber)
    totalPages = Selection.Information(wdNumberOfPagesInDocument)

    Dim defaultScope As String
    defaultScope = GetSetting("ErzyshVBA", "General", "LastRepeatScope", "2")

    Dim pilihan As String
    pilihan = InputBox( _
        "=== REPEAT LAST MACRO PER CAKUPAN HALAMAN ===" & vbCrLf & _
        "Macro terakhir: " & lastMacro & vbCrLf & _
        "Posisi saat ini: Halaman " & CStr(curPage) & " dari " & CStr(totalPages) & vbCrLf & vbCrLf & _
        "Pilih cakupan halaman:" & vbCrLf & _
        "1 = 1 Halaman Saat Ini (Halaman " & CStr(curPage) & ")" & vbCrLf & _
        "2 = Halaman Ini Sampai Selesai (Halaman " & CStr(curPage) & " s/d " & CStr(totalPages) & ", sebelumnya tidak diubah)" & vbCrLf & _
        "3 = Semua Halaman (Halaman 1 s/d " & CStr(totalPages) & ")" & vbCrLf & vbCrLf & _
        "Masukkan angka (1 - 3):", "Repeat Macro Batch", defaultScope)

    If StrPtr(pilihan) = 0 Then Exit Sub
    pilihan = Trim$(pilihan)
    If Len(pilihan) = 0 Then pilihan = defaultScope

    Select Case pilihan
        Case "1"
            SaveSetting "ErzyshVBA", "General", "LastRepeatScope", "1"
            UlangiMacroDenganCakupan "CURRENT_PAGE"
        Case "2"
            SaveSetting "ErzyshVBA", "General", "LastRepeatScope", "2"
            UlangiMacroDenganCakupan "CURRENT_TO_END"
        Case "3"
            SaveSetting "ErzyshVBA", "General", "LastRepeatScope", "3"
            UlangiMacroDenganCakupan "ALL_PAGES"
        Case Else
            MsgBox "Pilihan tidak valid! Masukkan angka 1, 2, atau 3.", vbExclamation, "Repeat Macro Batch"
    End Select
End Sub

Public Sub UlangiMacroHalamanIni()
    UlangiMacroDenganCakupan "CURRENT_PAGE"
End Sub

Public Sub UlangiMacroHalamanIniSampaiSelesai()
    UlangiMacroDenganCakupan "CURRENT_TO_END"
End Sub

Public Sub UlangiMacroSemuaHalaman()
    UlangiMacroDenganCakupan "ALL_PAGES"
End Sub

Public Sub UlangiMacroDenganCakupan(ByVal scopeMode As String)
    If Documents.Count = 0 Then Exit Sub

    Dim lastMacro As String
    lastMacro = GetSetting("ErzyshVBA", "General", "LastMacro", "")
    If Len(Trim$(lastMacro)) = 0 Then
        MsgBox "Belum ada riwayat macro yang dijalankan sebelumnya!", vbExclamation, "Repeat Macro Batch"
        Exit Sub
    End If

    If Selection.StoryType <> wdMainTextStory Then
        MsgBox "Kursor harus berada di badan utama dokumen (bukan di Header/Footer/TextBox)!", vbExclamation, "Repeat Macro Batch"
        Exit Sub
    End If

    Dim doc As Document
    Set doc = ActiveDocument

    Dim origStart As Long
    origStart = Selection.Range.Start

    Dim curPage As Long
    Dim totalPages As Long
    curPage = Selection.Information(wdActiveEndPageNumber)
    totalPages = Selection.Information(wdNumberOfPagesInDocument)

    ' Collapse selection before reading \Page bookmark while ScreenUpdating is active
    Dim collapseRng As Range
    Set collapseRng = doc.Range(origStart, origStart)
    collapseRng.Select

    Dim pageRng As Range
    Set pageRng = doc.Bookmarks("\Page").Range

    Dim scopeStart As Long
    Dim scopeEnd As Long
    Dim scopeLabel As String

    Select Case UCase$(Trim$(scopeMode))
        Case "CURRENT_PAGE"
            scopeStart = pageRng.Start
            scopeEnd = pageRng.End
            scopeLabel = "Halaman " & CStr(curPage) & " saja"
        Case "CURRENT_TO_END"
            scopeStart = pageRng.Start
            scopeEnd = doc.Content.End
            scopeLabel = "Halaman " & CStr(curPage) & " s/d " & CStr(totalPages) & " (halaman sebelumnya tetap)"
        Case "ALL_PAGES"
            scopeStart = doc.Content.Start
            scopeEnd = doc.Content.End
            scopeLabel = "Semua Halaman (1 s/d " & CStr(totalPages) & ")"
        Case Else
            Exit Sub
    End Select

    If scopeEnd <= scopeStart Then
        MsgBox "Rentang halaman target kosong.", vbExclamation, "Repeat Macro Batch"
        Exit Sub
    End If

    Dim targetRng As Range
    Set targetRng = doc.Range(scopeStart, scopeEnd)

    Dim undoRec As UndoRecord
    Dim ownUndo As Boolean
    Set undoRec = Application.UndoRecord
    ownUndo = Not undoRec.IsRecordingCustomRecord
    If ownUndo Then
        undoRec.StartCustomRecord "Repeat Batch: " & lastMacro
    End If

    Dim processedCount As Long
    Dim itemTypeLabel As String
    Dim errNum As Long
    Dim errDesc As String
    processedCount = 0
    itemTypeLabel = ""

    isRepeatExecution = True
    isSilentExecution = True
    isBatchRepeatExecution = True
    Application.ScreenUpdating = False

    On Error GoTo BatchCleanUp

    Select Case lastMacro
        ' Table macros: iterate each table starting within target scope
        Case "FormatTabelTeknik", "FormatTabelAPA", "SetSpasiTabel15", "SetSpasiTabel10", _
             "KunciBarisTabel", "AutoFitTabelLebarHalaman", "TambahZebraShadingTabel", _
             "UbahWarnaHeaderTabel", "TerapkanPresetTabel"
            itemTypeLabel = "tabel"
            Dim tblList As New Collection
            Dim tbl As Table
            For Each tbl In targetRng.Tables
                If tbl.Range.Start >= scopeStart And tbl.Range.Start < scopeEnd Then
                    tblList.Add tbl
                End If
            Next tbl

            Dim idx As Long
            Dim cellRng As Range
            For idx = 1 To tblList.Count
                Set tbl = tblList(idx)
                Set cellRng = tbl.Range.Cells(1).Range
                cellRng.Collapse wdCollapseStart
                cellRng.Select
                JalankanMacroByName lastMacro
                processedCount = processedCount + 1
            Next idx

        ' Single-equation macro: iterate each OMath within target scope
        Case "NomoriPersamaanTepiKanan"
            itemTypeLabel = "equation"
            Dim omList As New Collection
            Dim om As OMath
            For Each om In targetRng.OMaths
                If om.Range.Start >= scopeStart And om.Range.Start < scopeEnd Then
                    omList.Add om
                End If
            Next om

            Dim omIdx As Long
            For omIdx = 1 To omList.Count
                Set om = omList(omIdx)
                om.Range.Select
                JalankanMacroByName lastMacro
                processedCount = processedCount + 1
            Next omIdx

        ' Range / Paragraph / Multi-Equation macros
        Case "FormatIndentasiPintar", "FormatEquationTNR", "ConvertLatexMarkdown", _
             "RapikanSpasiDanFormat", "NonBreakingSpaceSatuanTeknik", _
             "FormatHeading1Bab", "FormatHeading2SubBab", "FormatHeading3SubSubBab", _
             "AICopilotPolesAkademik", "AICopilotTeksKeLatex", "AICopilotTerjemahkanAbstrak", _
             "AICopilotPeriksaTataBahasa", "AICopilotGenerateAbstrak"
            targetRng.Select
            JalankanMacroByName lastMacro
            processedCount = 1

        ' Other / Document-wide macros
        Case Else
            JalankanMacroByName lastMacro
            processedCount = 1
    End Select

BatchCleanUp:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next

    isRepeatExecution = False
    isSilentExecution = False
    isBatchRepeatExecution = False

    If ownUndo And undoRec.IsRecordingCustomRecord Then
        undoRec.EndCustomRecord
    End If

    If origStart > doc.Content.End Then origStart = doc.Content.End
    doc.Range(origStart, origStart).Select
    Application.ScreenUpdating = True

    If errNum <> 0 Then
        MsgBox "Gagal menjalankan batch repeat '" & lastMacro & "' pada " & scopeLabel & "." & vbCrLf & _
               "Error: " & errDesc, vbExclamation, "Error Repeat Batch"
    ElseIf Len(itemTypeLabel) > 0 Then
        If processedCount = 0 Then
            MsgBox "Tidak ditemukan " & itemTypeLabel & " pada cakupan: " & scopeLabel & ".", vbInformation, "Repeat Macro Batch"
        Else
            MsgBox "Selesai! Macro '" & lastMacro & "' diterapkan ke " & CStr(processedCount) & " " & itemTypeLabel & "." & vbCrLf & _
                   "Cakupan: " & scopeLabel, vbInformation, "Repeat Macro Batch"
        End If
    Else
        MsgBox "Selesai! Macro '" & lastMacro & "' diterapkan pada cakupan: " & scopeLabel & ".", vbInformation, "Repeat Macro Batch"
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
