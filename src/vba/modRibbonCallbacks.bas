Attribute VB_Name = "modRibbonCallbacks"
Option Explicit

' ==============================================================================
'  ERZYSH FLUENT RIBBON UI EVENT CALLBACKS
'  Handles click events from customUI14.xml tab "ERZYSH TOOLS"
' ==============================================================================

Public Sub OnRibbonButtonClick(control As Object)
    On Error GoTo CatchRibbonErr

    Select Case control.Id
        ' Group: Menu & Repeat
        Case "btnModMenu": ErzyshModMenu
        Case "btnRepeat": UlangiMacroTerakhir
        Case "btnHotkeys": PasangSemuaHotkeySekaligus
        
        ' Group: Tables
        Case "btnTableBJ41": FormatTabelTeknik
        Case "btnTableAPA": FormatTabelAPA
        Case "btnTableAntiSplit": KunciBarisTabel
        Case "btnTableAutoFit": AutoFitTabelLebarHalaman
        Case "btnTableZebra": TambahZebraShadingTabel
        
        ' Group: Equations & LaTeX
        Case "btnEqFormat": FormatEquationTNR
        Case "btnEqLatex": ConvertLatexMarkdown
        Case "btnEqNumber": NomoriPersamaanTepiKanan
        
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
        Case "btnCapEq": SisipCaptionPersamaan
        Case "btnCapSum": SisipCaptionSumber
        Case "btnUpdateFields": UpdateSemuaNomorDokumen
        
        ' Group: AI Copilot
        Case "btnAIPolish": AICopilotPolesAkademik
        Case "btnAILatex": AICopilotTeksKeLatex
        Case "btnAITranslate": AICopilotTerjemahkanAbstrak
        Case "btnAIApiKey": AICopilotAturApiKey
        
        ' Group: System & License
        Case "btnCheckUpdate": CekUpdateGitHubManual
        Case "btnLicenseInfo": TampilkanStatusLisensi
        
        Case Else
            MsgBox "Tombol pita tidak dikenal: " & control.Id, vbExclamation, "Ribbon Callback"
    End Select
    Exit Sub

CatchRibbonErr:
    MsgBox "Terjadi kesalahan pada tombol Ribbon [" & control.Id & "]:" & vbCrLf & Err.Description, vbCritical, "Ribbon Error"
End Sub
