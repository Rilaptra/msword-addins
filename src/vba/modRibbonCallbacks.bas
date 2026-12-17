Attribute VB_Name = "modRibbonCallbacks"
Option Explicit

' ==============================================================================
'  ERZYSH FLUENT RIBBON UI EVENT CALLBACKS
'  Handles click events from customUI14.xml tab "ERZYSH TOOLS"
' ==============================================================================

Private m_RibbonUI As Object

Public Sub OnRibbonLoad(ribbon As Object)
    On Error Resume Next
    Set m_RibbonUI = ribbon
    On Error GoTo 0
End Sub

Public Sub InvalidateErzyshRibbon()
    On Error Resume Next
    If Not m_RibbonUI Is Nothing Then
        m_RibbonUI.InvalidateControl "btnErzyshAccount"
        m_RibbonUI.Invalidate
    End If
    On Error GoTo 0
End Sub

Public Sub GetRibbonAccountLabel(control As Object, ByRef returnedVal)
    On Error Resume Next
    If IsErzyshConnected() Then
        Dim uname As String
        uname = GetErzyshUsername()
        If Len(uname) > 0 Then
            If Len(uname) > 12 Then uname = Left$(uname, 11) & "."
            returnedVal = "@" & uname
        Else
            returnedVal = "Connected"
        End If
    Else
        returnedVal = "Login" & vbCrLf & "Erzysh"
    End If
    On Error GoTo 0
End Sub

Public Sub GetRibbonAccountScreentip(control As Object, ByRef returnedVal)
    On Error Resume Next
    If IsErzyshConnected() Then
        Dim uname As String
        uname = GetErzyshUsername()
        returnedVal = "Erzysh Cloud Terhubung (@" & IIf(Len(uname) > 0, uname, "Active") & ")"
    Else
        returnedVal = "Login 1-Klik ke Akun Erzysh"
    End If
    On Error GoTo 0
End Sub

Public Sub OnRibbonButtonClick(control As Object)
    If control Is Nothing Then Exit Sub
    On Error GoTo CatchRibbonErr

    Select Case control.Id
        Case "btnModMenu", "btnRepeat", "btnRepeatCurrentPage", "btnRepeatFromHereToEnd", _
             "btnRepeatAllPages", "btnRepeatBatch", "btnCopyFormat", "btnPasteFormat", "btnHotkeys", "btnCheckUpdate", "btnLicenseInfo", _
             "btnErzyshAccount", "btnErzyshLogin", "btnErzyshManualToken", "btnErzyshLogout", "btnErzyshHelp"
            ' Unlocked in Community Edition
        Case Else
            If Not modSecurity.CheckFeatureAccess(control.Id) Then Exit Sub
    End Select

    Select Case control.Id
        ' Group: Menu & Repeat
        Case "btnModMenu": ErzyshModMenu
        Case "btnRepeat": UlangiMacroTerakhir
        Case "btnRepeatCurrentPage": UlangiMacroHalamanIni
        Case "btnRepeatFromHereToEnd": UlangiMacroHalamanIniSampaiSelesai
        Case "btnRepeatAllPages": UlangiMacroSemuaHalaman
        Case "btnRepeatBatch": UlangiMacroBatch
        Case "btnCopyFormat": SalinFormatPintar
        Case "btnPasteFormat": TempelFormatPintar
        Case "btnHotkeys": PasangSemuaHotkeySekaligus
        
        ' Group: Template Skripsi
        Case "btnTemplateFull": BuatTemplateSkripsiLengkap
        Case "btnCoverThesis": BuatCoverSkripsi
        Case "btnApprovalSheet": BuatHalamanPengesahan
        Case "btnAutoTOC": BuatDaftarIsiOtomatis

        ' Group: Style & Heading
        Case "btnHeading1": FormatHeading1Bab
        Case "btnHeading2": FormatHeading2SubBab
        Case "btnHeading3": FormatHeading3SubSubBab
        Case "btnStdStyles": StandarisasiSemuaStyleDokumen
        
        ' Group: Tables
        Case "btnTableBJ41": FormatTabelTeknik
        Case "btnTableAPA": FormatTabelAPA
        Case "btnTableSpasi15": SetSpasiTabel15
        Case "btnTableSpasi10": SetSpasiTabel10
        Case "btnTableAntiSplit": KunciBarisTabel
        Case "btnTableAutoFit": AutoFitTabelLebarHalaman
        Case "btnTableZebra": TambahZebraShadingTabel
        Case "btnTableHeaderColor": UbahWarnaHeaderTabel
        Case "btnTableSavePreset": SimpanPresetTabel
        Case "btnTableApplyPreset": TerapkanPresetTabel
        Case "btnTableClonePreset": SisipCloneTabelPreset
        Case "btnTableSmartWidth": DistribusiKolomProporsional
        Case "btnTableSmartAlign": RapikanAlignmentAngkaTabel
        Case "btnTableAutoNumber": NomorOtomatisKolomTabel
        Case "btnTableSort": SortirTabelCepat
        Case "btnTableCleanup": BersihkanDanGabungSelTabel
        
        ' Group: Equations & LaTeX
        Case "btnEqLatex": ConvertLatexMarkdown
        Case "btnEqFormat": FormatEquationTNR
        Case "btnEqNumber": NomoriPersamaanTepiKanan
        Case "btnEqAlignEquals": SejajarkanTandaSamaDenganEquation
        
        ' Group: Typography & Layout
        Case "btnIndentSmart": FormatIndentasiPintar
        Case "btnImgCopyFmt": CopyFormatGambar
        Case "btnImgPasteFmt": PasteFormatGambar
        Case "btnImgSizeMode": AturModeUkuranGambar
        Case "btnMarginsSkripsi": SetMarginSkripsiStandard
        Case "btnMargins3333": SetMarginStandard3333
        Case "btnCleanSpacing": RapikanSpasiDanFormat
        Case "btnUnitsNBSP": NonBreakingSpaceSatuanTeknik
        
        ' Group: Captions & Fields
        Case "btnCounterBab": PasangCounterBab
        Case "btnCapGam": SisipCaptionGambar
        Case "btnCapTab": SisipCaptionTabel
        Case "btnCapGraf": SisipCaptionGrafik
        Case "btnCapLam": SisipCaptionLampiran
        Case "btnCapEq": SisipCaptionPersamaan
        Case "btnCapSum": SisipCaptionSumber
        Case "btnRefFig": SisipCrossReferenceGambar
        Case "btnRefTab": SisipCrossReferenceTabel
        Case "btnUpdateFields": UpdateSemuaNomorDokumen
        
        ' Group: AI Copilot
        Case "btnAIPolish": AICopilotPolesAkademik
        Case "btnAILatex": AICopilotTeksKeLatex
        Case "btnAITranslate": AICopilotTerjemahkanAbstrak
        Case "btnAIProofread": AICopilotPeriksaTataBahasa
        Case "btnAIAbstract": AICopilotGenerateAbstrak
        Case "btnAIApiKey": AICopilotAturApiKey
        
        ' Group: Erzysh Sync
        Case "btnErzyshAccount": ErzyshAccountAction
        Case "btnErzyshLogin": ErzyshLoginBrowser
        Case "btnErzyshManualToken": ErzyshSetupManualToken
        Case "btnErzyshLogout": ErzyshLogout
        Case "btnErzyshPull": ErzyshSyncPullContext
        Case "btnErzyshInsertNote": ErzyshInsertNoteToDoc
        Case "btnErzyshSaveNote": ErzyshSaveSelectionToNote
        Case "btnErzyshAIDraft": ErzyshAIDraftFromNote
        Case "btnErzyshHelp": OpenErzyshWordHelp

        ' Group: System & License
        Case "btnReloadWord": ReloadWordAddin
        Case "btnCheckUpdate": CekUpdateGitHubManual
        Case "btnLicenseInfo": TampilkanStatusLisensi
        
        Case Else
            MsgBox "Tombol pita tidak dikenal: " & control.Id, vbExclamation, "Ribbon Callback"
    End Select
    Exit Sub

CatchRibbonErr:
    Dim errNum As Long
    Dim errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    ResetFastModeState
    MsgBox "Terjadi kesalahan pada tombol Ribbon [" & control.Id & "] (Error #" & errNum & "):" & vbCrLf & errDesc, vbCritical, "Ribbon Error"
End Sub
