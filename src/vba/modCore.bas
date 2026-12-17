Attribute VB_Name = "modCore"
Option Explicit

' ==============================================================================
'  ERZYSH VBA TOOLS - CORE SYSTEM & DISPATCHER ENGINE
'  Developer : Rilaptra (goodgamerizqi@gmail.com)
'  Repository: https://github.com/Rilaptra/msword-addins.git
' ==============================================================================

Public Const ERZYSH_APP_NAME As String = "Erzysh VBA Tools"
Public Const ERZYSH_VERSION As String = "1.3.3"
Public Const GITHUB_REPO_OWNER As String = "Rilaptra"
Public Const GITHUB_REPO_NAME As String = "msword-addins"

' Flags for internal execution state
Public isRepeatExecution As Boolean
Public isSilentExecution As Boolean
Public isBatchRepeatExecution As Boolean

' Fast Mode & Settings Cache state
Private mFastDepth As Long
Private mSavedScreenUpdating As Boolean
Private mSavedPagination As Boolean
Private mSavedCheckSpelling As Boolean
Private mSavedCheckGrammar As Boolean
Private mPaginationSuspended As Boolean
Private mLastStatusTime As Double
Private mSettingsCache As Object
Private mLoadedSections As Object

' ==============================================================================
' 0. SHARED PERFORMANCE CONTRACT (FAST MODE & SETTINGS CACHE)
' ==============================================================================
Public Sub BeginFastMode(Optional ByVal suspendPagination As Boolean = True, Optional ByVal statusText As String = "")
    On Error Resume Next
    If mFastDepth <= 0 Then
        mFastDepth = 0
        mSavedScreenUpdating = True
        mSavedPagination = True
        mSavedCheckSpelling = True
        mSavedCheckGrammar = True

        mSavedScreenUpdating = Application.ScreenUpdating
        mSavedPagination = Options.Pagination
        mSavedCheckSpelling = Options.CheckSpellingAsYouType
        mSavedCheckGrammar = Options.CheckGrammarAsYouType

        Application.ScreenUpdating = False
        Options.CheckSpellingAsYouType = False
        Options.CheckGrammarAsYouType = False

        If suspendPagination Then
            Options.Pagination = False
            mPaginationSuspended = True
        Else
            mPaginationSuspended = False
        End If
    ElseIf suspendPagination And Not mPaginationSuspended Then
        Options.Pagination = False
        mPaginationSuspended = True
    End If

    mFastDepth = mFastDepth + 1
    If Len(statusText) > 0 Then
        UpdateFastStatus statusText, True
    End If
    On Error GoTo 0
End Sub

Public Sub EndFastMode()
    On Error Resume Next
    If mFastDepth <= 0 Then
        mFastDepth = 0
        Exit Sub
    End If

    mFastDepth = mFastDepth - 1
    If mFastDepth = 0 Then
        Options.CheckGrammarAsYouType = mSavedCheckGrammar
        Options.CheckSpellingAsYouType = mSavedCheckSpelling
        If mPaginationSuspended Then
            Options.Pagination = mSavedPagination
            mPaginationSuspended = False
        End If
        Application.StatusBar = ""
        Application.ScreenUpdating = mSavedScreenUpdating
        Application.ScreenRefresh
    End If
    On Error GoTo 0
End Sub

Public Sub ResetFastModeState()
    On Error Resume Next
    If mFastDepth > 0 Then
        Options.CheckGrammarAsYouType = mSavedCheckGrammar
        Options.CheckSpellingAsYouType = mSavedCheckSpelling
        If mPaginationSuspended Then
            Options.Pagination = mSavedPagination
        End If
        Application.ScreenUpdating = mSavedScreenUpdating
    Else
        Application.ScreenUpdating = True
    End If
    mFastDepth = 0
    mPaginationSuspended = False
    mLastStatusTime = 0
    Application.StatusBar = ""
    Application.ScreenRefresh
    On Error GoTo 0
End Sub

Public Sub UpdateFastStatus(ByVal msg As String, Optional ByVal forceUpdate As Boolean = False)
    On Error Resume Next
    Dim t As Double
    t = Timer
    If Not forceUpdate Then
        If t >= mLastStatusTime Then
            If (t - mLastStatusTime) < 0.15 Then Exit Sub
        Else
            If ((86400# - mLastStatusTime) + t) < 0.15 Then Exit Sub
        End If
    End If
    Application.StatusBar = msg
    mLastStatusTime = t
    On Error GoTo 0
End Sub

Private Function GetSettingsCache() As Object
    On Error Resume Next
    If mSettingsCache Is Nothing Then
        Set mSettingsCache = CreateObject("Scripting.Dictionary")
    End If
    Set GetSettingsCache = mSettingsCache
    On Error GoTo 0
End Function

Public Function GetSettingCached(ByVal section As String, ByVal key As String, Optional ByVal defaultVal As String = "") As String
    On Error Resume Next
    Dim cache As Object
    Set cache = GetSettingsCache()
    Dim cacheKey As String
    cacheKey = section & "|" & key
    If Not cache Is Nothing Then
        If cache.Exists(cacheKey) Then
            GetSettingCached = CStr(cache(cacheKey))
            Exit Function
        End If
    End If

    Dim val As String
    val = GetSetting("ErzyshVBA", section, key, defaultVal)
    If Not cache Is Nothing Then
        cache(cacheKey) = val
    End If
    GetSettingCached = val
    On Error GoTo 0
End Function

Public Sub SaveSettingCached(ByVal section As String, ByVal key As String, ByVal value As String)
    On Error Resume Next
    Dim cache As Object
    Set cache = GetSettingsCache()
    Dim cacheKey As String
    cacheKey = section & "|" & key
    If Not cache Is Nothing Then
        If cache.Exists(cacheKey) Then
            If CStr(cache(cacheKey)) = value Then Exit Sub
        End If
    End If

    SaveSetting "ErzyshVBA", section, key, value
    If Not cache Is Nothing Then
        cache(cacheKey) = value
    End If
    On Error GoTo 0
End Sub

Public Sub ClearSettingCache(ByVal section As String, ByVal key As String)
    On Error Resume Next
    Dim cache As Object
    Set cache = GetSettingsCache()
    If Not cache Is Nothing Then
        Dim cacheKey As String
        cacheKey = section & "|" & key
        If cache.Exists(cacheKey) Then
            cache.Remove cacheKey
        End If
    End If
    On Error GoTo 0
End Sub

Public Sub PreloadSettingsSection(ByVal section As String)
    On Error Resume Next
    If mLoadedSections Is Nothing Then
        Set mLoadedSections = CreateObject("Scripting.Dictionary")
    End If
    If Not mLoadedSections Is Nothing Then
        If mLoadedSections.Exists(section) Then Exit Sub
        mLoadedSections(section) = True
    End If

    Dim cache As Object
    Set cache = GetSettingsCache()
    If cache Is Nothing Then Exit Sub

    Dim allPairs As Variant
    allPairs = GetAllSettings("ErzyshVBA", section)
    If IsEmpty(allPairs) Then Exit Sub

    Dim i As Long
    For i = LBound(allPairs, 1) To UBound(allPairs, 1)
        cache(section & "|" & CStr(allPairs(i, 0))) = CStr(allPairs(i, 1))
    Next i
    On Error GoTo 0
End Sub

' ==============================================================================
' 1. AUTO-EXEC & LIFECYCLE HOOKS
' ==============================================================================
Sub AutoExec()
    ' Called automatically when Microsoft Word starts with this template in STARTUP
    On Error Resume Next
    
    ' Initialize security environment (24-hour TTL license checked automatically)
    InitSecurityContext
    
    ' Auto-bind default hotkeys on Word startup (silently, no Normal.dotm dirty prompt)
    PasangHotkeySilent
    
    ' Record startup timestamp
    SaveSettingCached "System", "LastStartup", CStr(Now)
    
    ' Defer post-update changelog check so Word startup stays snappy
    Application.OnTime When:=Now + TimeValue("00:00:02"), Name:="modUpdater.CekTampilkanChangelogPascaUpdate"
    
    ' Defer update check so Word startup never blocks on network/shell I/O
    Dim autoCheck As String
    autoCheck = GetSettingCached("General", "AutoCheckUpdate", "1")
    If autoCheck = "1" Then
        Application.OnTime When:=Now + TimeValue("00:00:05"), Name:="modUpdater.CekUpdateGitHubSilent"
    End If
    On Error GoTo 0
End Sub

Public Sub AutoExit()
    ' Called automatically when Microsoft Word closes (24-hour license is preserved)
    On Error Resume Next
    On Error GoTo 0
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
    lastMacro = GetSettingCached("General", "LastMacro", "")

    If Len(Trim$(lastMacro)) = 0 Then
        MsgBox "Belum ada riwayat macro yang dijalankan sebelumnya!", vbExclamation, "Repeat Macro (Ctrl+Shift+R)"
        Exit Sub
    End If

    ' Aktifkan flag bypass agar macro menggunakan preferensi terakhir tanpa prompt
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Repeat: " & lastMacro)
    BeginFastMode True, "Menjalankan ulang: " & lastMacro & "..."
    isRepeatExecution = True
    On Error GoTo ResetFlag

    JalankanMacroByName lastMacro

ResetFlag:
    Dim errNum As Long
    Dim errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    isRepeatExecution = False
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0
    If errNum <> 0 And Not isSilentExecution Then
        MsgBox "Gagal menjalankan ulang macro '" & lastMacro & "'." & vbCrLf & _
               "Error: " & errDesc, vbExclamation, "Error Repeat Macro"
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
        Case "SisipCloneTabelPreset": SisipCloneTabelPreset
        Case "DistribusiKolomProporsional": DistribusiKolomProporsional
        Case "RapikanAlignmentAngkaTabel": RapikanAlignmentAngkaTabel
        Case "NomorOtomatisKolomTabel": NomorOtomatisKolomTabel
        Case "SortirTabelCepat": SortirTabelCepat
        Case "BersihkanDanGabungSelTabel": BersihkanDanGabungSelTabel
        
        ' Equations & LaTeX
        Case "FormatEquationTNR": FormatEquationTNR
        Case "ConvertLatexMarkdown": ConvertLatexMarkdown
        Case "NomoriPersamaanTepiKanan": NomoriPersamaanTepiKanan
        Case "SejajarkanTandaSamaDenganEquation": SejajarkanTandaSamaDenganEquation
        
        ' Typography, Images & Margins
        Case "SalinFormatPintar": SalinFormatPintar
        Case "TempelFormatPintar": TempelFormatPintar
        Case "FormatIndentasiPintar": FormatIndentasiPintar
        Case "CopyFormatGambar": CopyFormatGambar
        Case "PasteFormatGambar": PasteFormatGambar
        Case "AturModeUkuranGambar": AturModeUkuranGambar
        Case "SmartIndentOrPasteImageFormat": SmartIndentOrPasteImageFormat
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
        
        ' Erzysh Cloud Sync
        Case "ErzyshAccountAction": ErzyshAccountAction
        Case "ErzyshLoginBrowser": ErzyshLoginBrowser
        Case "ErzyshLogout": ErzyshLogout
        Case "ErzyshSyncPullContext": ErzyshSyncPullContext
        Case "ErzyshInsertNoteToDoc": ErzyshInsertNoteToDoc
        Case "ErzyshSaveSelectionToNote": ErzyshSaveSelectionToNote
        Case "ErzyshAIDraftFromNote": ErzyshAIDraftFromNote
        Case "ErzyshSetupManualToken": ErzyshSetupManualToken
        Case "OpenErzyshWordHelp": OpenErzyshWordHelp

        ' System & Menu
        Case "ErzyshModMenu": ErzyshModMenu
        Case "HotkeyManager": HotkeyManager
        Case "CekUpdateGitHubManual": CekUpdateGitHubManual
        Case "TampilkanStatusLisensi": TampilkanStatusLisensi
        Case "ReloadWordAddin": ReloadWordAddin
        
        Case Else
            Application.Run macroName
    End Select
End Sub

Public Sub UlangiMacroBatch()
    If Documents.Count = 0 Then Exit Sub

    Dim lastMacro As String
    lastMacro = GetSettingCached("General", "LastMacro", "")
    If Len(Trim$(lastMacro)) = 0 Then
        MsgBox "Belum ada riwayat macro yang dijalankan sebelumnya!", vbExclamation, "Repeat Macro Batch (Ctrl+Shift+B)"
        Exit Sub
    End If

    Dim curPage As Long
    Dim totalPages As Long
    curPage = Selection.Information(wdActiveEndPageNumber)
    totalPages = Selection.Information(wdNumberOfPagesInDocument)

    Dim defaultScope As String
    defaultScope = GetSettingCached("General", "LastRepeatScope", "2")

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
            SaveSettingCached "General", "LastRepeatScope", "1"
            UlangiMacroDenganCakupan "CURRENT_PAGE"
        Case "2"
            SaveSettingCached "General", "LastRepeatScope", "2"
            UlangiMacroDenganCakupan "CURRENT_TO_END"
        Case "3"
            SaveSettingCached "General", "LastRepeatScope", "3"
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
    lastMacro = GetSettingCached("General", "LastMacro", "")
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

    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Repeat Batch: " & lastMacro)

    Dim processedCount As Long
    Dim itemTypeLabel As String
    Dim errNum As Long
    Dim errDesc As String
    processedCount = 0
    itemTypeLabel = ""

    isRepeatExecution = True
    isSilentExecution = True
    isBatchRepeatExecution = True
    BeginFastMode True, "Batch Repeat: " & lastMacro & " (" & scopeLabel & ")..."

    On Error GoTo BatchCleanUp

    Select Case lastMacro
        ' Table macros: iterate each table starting within target scope
        Case "FormatTabelTeknik", "FormatTabelAPA", "SetSpasiTabel15", "SetSpasiTabel10", _
             "KunciBarisTabel", "AutoFitTabelLebarHalaman", "TambahZebraShadingTabel", _
             "UbahWarnaHeaderTabel", "TerapkanPresetTabel", "DistribusiKolomProporsional", _
             "RapikanAlignmentAngkaTabel", "NomorOtomatisKolomTabel", "SortirTabelCepat", _
             "BersihkanDanGabungSelTabel"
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
                UpdateFastStatus "Batch " & lastMacro & ": tabel " & CStr(idx) & "/" & CStr(tblList.Count)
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
                UpdateFastStatus "Batch " & lastMacro & ": equation " & CStr(omIdx) & "/" & CStr(omList.Count)
                Set om = omList(omIdx)
                om.Range.Select
                JalankanMacroByName lastMacro
                processedCount = processedCount + 1
            Next omIdx

        ' Range / Paragraph / Multi-Equation / Image macros
        Case "FormatIndentasiPintar", "PasteFormatGambar", "FormatEquationTNR", "ConvertLatexMarkdown", _
             "RapikanSpasiDanFormat", "NonBreakingSpaceSatuanTeknik", _
             "FormatHeading1Bab", "FormatHeading2SubBab", "FormatHeading3SubSubBab", _
             "AICopilotPolesAkademik", "AICopilotTeksKeLatex", "AICopilotTerjemahkanAbstrak", _
             "AICopilotPeriksaTataBahasa", "AICopilotGenerateAbstrak"
            UpdateFastStatus "Batch " & lastMacro & "..."
            targetRng.Select
            JalankanMacroByName lastMacro
            processedCount = 1

        ' Other / Document-wide macros
        Case Else
            UpdateFastStatus "Batch " & lastMacro & "..."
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

    If Not doc Is Nothing Then
        If origStart < doc.Content.Start Then origStart = doc.Content.Start
        If origStart > doc.Content.End Then origStart = doc.Content.End
        doc.Range(origStart, origStart).Select
    End If

    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0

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
    If isRepeatExecution Or isBatchRepeatExecution Then Exit Sub
    On Error Resume Next
    SaveSettingCached "General", "LastMacro", namaMacro
    
    ' Push to recent history stack (max 5 items)
    Dim h1 As String, h2 As String, h3 As String, h4 As String
    h1 = GetSettingCached("General", "History1", "")
    h2 = GetSettingCached("General", "History2", "")
    h3 = GetSettingCached("General", "History3", "")
    h4 = GetSettingCached("General", "History4", "")
    
    If namaMacro <> h1 Then
        SaveSettingCached "General", "History5", h4
        SaveSettingCached "General", "History4", h3
        SaveSettingCached "General", "History3", h2
        SaveSettingCached "General", "History2", h1
        SaveSettingCached "General", "History1", namaMacro
    End If
    On Error GoTo 0
End Sub

Public Function AmbilRiwayatMacro(ByVal index As Long) As String
    AmbilRiwayatMacro = GetSettingCached("General", "History" & CStr(index), "")
End Function

' ==============================================================================
' 3. NOTIFICATION & TOAST HELPER
' ==============================================================================
Public Function BeginUndoGroup(ByVal label As String) As Boolean
    On Error Resume Next
    Dim ur As UndoRecord
    Set ur = Application.UndoRecord
    If Not ur.IsRecordingCustomRecord Then
        ur.StartCustomRecord label
        BeginUndoGroup = True
    Else
        BeginUndoGroup = False
    End If
    On Error GoTo 0
End Function

Public Sub EndUndoGroup(ByVal ownUndo As Boolean)
    On Error Resume Next
    If ownUndo Then
        Dim ur As UndoRecord
        Set ur = Application.UndoRecord
        If ur.IsRecordingCustomRecord Then
            ur.EndCustomRecord
        End If
    End If
    On Error GoTo 0
End Sub

Public Sub NotifyUser(ByVal msg As String, Optional ByVal title As String = "Erzysh VBA Tools", Optional ByVal iconType As VbMsgBoxStyle = vbInformation)
    If Not isSilentExecution Then
        MsgBox msg, iconType, title
    End If
End Sub

Public Sub ReloadWordAddin()
    Dim repoPath As String
    repoPath = GetSettingCached("System", "RepoPath", "C:\SHEVA\Project\msword-addins")

    Dim scriptPath As String
    scriptPath = repoPath & "\scripts\reload-word.ps1"

    If Len(Dir$(scriptPath)) = 0 Then
        MsgBox "Script reload tidak ditemukan di:" & vbCrLf & scriptPath, vbExclamation, "Reload Word"
        Exit Sub
    End If

    On Error GoTo ErrReload
    Dim cmd As String
    cmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -File """ & scriptPath & """"
    CreateObject("WScript.Shell").Run cmd, 1, False
    Exit Sub

ErrReload:
    MsgBox "Gagal menjalankan script reload Word:" & vbCrLf & Err.Description, vbExclamation, "Reload Word"
End Sub
