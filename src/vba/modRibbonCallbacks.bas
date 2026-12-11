Attribute VB_Name = "modRibbonCallbacks"
Option Explicit

' ==============================================================================
'  ERZYSH FLUENT RIBBON UI EVENT CALLBACKS
'  Handles click events from customUI14.xml tab "ERZYSH TOOLS"
' ==============================================================================

Public Sub OnRibbonButtonClick(control As Object)
    If control Is Nothing Then Exit Sub
    On Error GoTo CatchRibbonErr

    Select Case control.Id
        Case "btnModMenu", "btnRepeat", "btnRepeatCurrentPage", "btnRepeatFromHereToEnd", _
             "btnRepeatAllPages", "btnRepeatBatch", "btnHotkeys", "btnCheckUpdate", "btnLicenseInfo"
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
