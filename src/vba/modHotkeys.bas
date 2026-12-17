Attribute VB_Name = "modHotkeys"
Option Explicit

' ==============================================================================
'  ERZYSH HOTKEY MANAGER & AUTO-BINDER
'  Configures global keyboard shortcuts across Word (NormalTemplate).
' ==============================================================================

Private Function GetAddonCustomizationContext() As Object
    On Error Resume Next
    Dim tpl As Template
    For Each tpl In Application.Templates
        If LCase$(tpl.FullName) = LCase$(ThisDocument.FullName) Then
            Set GetAddonCustomizationContext = tpl
            Exit Function
        End If
    Next tpl
    Set GetAddonCustomizationContext = ThisDocument
    On Error GoTo 0
End Function

Public Sub PasangHotkeySilent()
    ' Dipanggil otomatis oleh AutoExec() agar hotkey langsung aktif tanpa setup manual
    On Error Resume Next
    Dim wasSaved As Boolean
    Dim normSaved As Boolean
    wasSaved = ThisDocument.Saved
    normSaved = NormalTemplate.Saved

    CustomizationContext = GetAddonCustomizationContext()
    BindAllDefaultKeys

    ' Also bind in NormalTemplate so built-in CopyFormat/PasteFormat (Ctrl+Shift+C/V)
    ' do not shadow the add-in's keybindings, while preserving NormalTemplate.Saved.
    CustomizationContext = NormalTemplate
    BindAllDefaultKeys

    ThisDocument.Saved = wasSaved
    NormalTemplate.Saved = normSaved
    On Error GoTo 0
End Sub

Public Sub BakeHotkeysForBuild()
    ' Dipanggil oleh scripts/build.ps1 agar seluruh 11 hotkey tertanam permanen di dalam .dotm
    On Error Resume Next
    CustomizationContext = ThisDocument
    BindAllDefaultKeys
    ThisDocument.Saved = False
    On Error GoTo 0
End Sub

Private Sub EnsureKeyBinding(ByVal commandName As String, ByVal kc As Long)
    On Error Resume Next
    Dim kb As KeyBinding
    Set kb = FindKey(kc)
    If Not kb Is Nothing Then
        If kb.KeyCategory = wdKeyCategoryMacro Then
            If StrComp(kb.Command, commandName, vbTextCompare) = 0 Then
                Exit Sub
            End If
        End If
    End If
    KeyBindings.Add wdKeyCategoryMacro, commandName, kc
    On Error GoTo 0
End Sub

Private Sub BindAllDefaultKeys()
    On Error Resume Next
    ' Menggunakan nama modul lengkap (Module.Sub) agar tidak bentrok dengan Normal.dotm
    ' 1. Format Tabel BJ 41 -> Ctrl + Shift + T
    EnsureKeyBinding "modTables.FormatTabelTeknik", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyT)

    ' 2. Format Equation (+ Auto LaTeX) -> Ctrl + Shift + E
    EnsureKeyBinding "modEquations.FormatEquationTNR", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyE)

    ' 3. Konversi Instan LaTeX Tanpa Prompt -> Ctrl + Shift + L
    EnsureKeyBinding "modEquations.ConvertLatexMarkdown", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyL)

    ' 4. Format Indentasi Pintar / Paste Format Gambar (Kontekstual) -> Ctrl + Shift + I
    EnsureKeyBinding "modImages.SmartIndentOrPasteImageFormat", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyI)

    ' 5. Repeat Macro Terakhir (Ala AutoCAD) -> Ctrl + Shift + R
    EnsureKeyBinding "modCore.UlangiMacroTerakhir", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyR)

    ' 6. Erzysh Mod Menu HUD -> Ctrl + Shift + M
    EnsureKeyBinding "modModMenu.ErzyshModMenu", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyM)

    ' 7. Sisip Caption Gambar -> Ctrl + Shift + G (Gambar; C & V dicadangkan untuk Format Painter)
    EnsureKeyBinding "modCaptions.SisipCaptionGambar", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyG)

    ' 7a. Copy Format Lintas Window -> Ctrl + Shift + C
    EnsureKeyBinding "modFormatPainter.SalinFormatPintar", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyC)

    ' 7b. Paste Format Lintas Window -> Ctrl + Shift + V
    EnsureKeyBinding "modFormatPainter.TempelFormatPintar", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyV)

    ' 8. Update Semua Nomor & Field -> Ctrl + Shift + U
    EnsureKeyBinding "modCaptions.UpdateSemuaNomorDokumen", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyU)

    ' 9. AI Copilot Poles Akademik -> Ctrl + Shift + A
    EnsureKeyBinding "modAICopilot.AICopilotPolesAkademik", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyA)

    ' 10. Hotkey Manager Menu -> Ctrl + Shift + H
    EnsureKeyBinding "modHotkeys.HotkeyManager", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyH)

    ' 11. Repeat Macro Batch (Cakupan Halaman) -> Ctrl + Shift + B
    EnsureKeyBinding "modCore.UlangiMacroBatch", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyB)

    ' 12. Pull Konteks Akademik & Smart Notebook Erzysh -> Ctrl + Shift + Y
    EnsureKeyBinding "modErzyshSync.ErzyshSyncPullContext", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyY)

    ' 13. Copy Format Gambar -> Ctrl + Shift + P (Picture; Paste via Ctrl+Shift+I)
    EnsureKeyBinding "modImages.CopyFormatGambar", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyP)
    On Error GoTo 0
End Sub

Private Sub ReleaseReservedKeyIfMacro(ByVal kc As Long)
    On Error Resume Next
    Dim kb As KeyBinding
    Set kb = FindKey(kc)
    If Not kb Is Nothing Then
        If kb.KeyCategory = wdKeyCategoryMacro Then
            kb.Clear
        End If
    End If
    On Error GoTo 0
End Sub

Sub PasangSemuaHotkeySekaligus()
    ' One-click setup: Automatically binds all main macros to both Add-in and NormalTemplate
    On Error Resume Next
    CustomizationContext = GetAddonCustomizationContext()
    BindAllDefaultKeys

    ' Also bind in NormalTemplate so built-in CopyFormat/PasteFormat (Ctrl+Shift+C/V)
    ' do not shadow the add-in's keybindings, while preserving NormalTemplate.Saved.
    CustomizationContext = NormalTemplate
    BindAllDefaultKeys
    ThisDocument.Saved = True

    CustomizationContext = NormalTemplate
    BindAllDefaultKeys
    If Not NormalTemplate.Saved Then
        NormalTemplate.Save
    End If
    On Error GoTo 0

    If Not isSilentExecution And Not isRepeatExecution Then
        MsgBox "SEMUA HOTKEY ERZYSH BERHASIL DIAKTIFKAN!" & vbCrLf & vbCrLf & _
               ChrW(8226) & " Ctrl + Shift + M  ->  Buka Erzysh Mod Menu HUD" & vbCrLf & _
               ChrW(8226) & " Ctrl + Shift + T  ->  Format Tabel BJ 41" & vbCrLf & _
               ChrW(8226) & " Ctrl + Shift + E  ->  Format Equation (TNR/Cambria & Inline/Display)" & vbCrLf & _
               ChrW(8226) & " Ctrl + Shift + L  ->  Konversi Instan LaTeX ke Equation" & vbCrLf & _
               ChrW(8226) & " Ctrl + Shift + I  ->  Indentasi Pintar (Teks) / Paste Format Gambar (Jika Gambar Aktif)" & vbCrLf & _
               ChrW(8226) & " Ctrl + Shift + R  ->  Repeat Macro Terakhir ala AutoCAD (Tanpa Prompt)" & vbCrLf & _
               ChrW(8226) & " Ctrl + Shift + B  ->  Repeat Macro Batch (1 Halaman / Halaman Ini s/d Selesai / Semua)" & vbCrLf & _
               ChrW(8226) & " Ctrl + Shift + C  ->  Copy Format Lintas Window (Gambar, Teks, Tabel)" & vbCrLf & _
               ChrW(8226) & " Ctrl + Shift + V  ->  Paste Format Lintas Window (Gambar, Teks, Tabel)" & vbCrLf & _
               ChrW(8226) & " Ctrl + Shift + G  ->  Sisip Caption Gambar Otomatis" & vbCrLf & _
               ChrW(8226) & " Ctrl + Shift + U  ->  Perbarui Semua Nomor & Field Dokumen" & vbCrLf & _
               ChrW(8226) & " Ctrl + Shift + A  ->  AI Copilot: Poles Gaya Bahasa Akademik" & vbCrLf & _
               ChrW(8226) & " Ctrl + Shift + P  ->  Copy Format Gambar (Alignment, Indent, W/H, Wrap Text)" & vbCrLf & _
               ChrW(8226) & " Ctrl + Shift + Y  ->  Erzysh Cloud: Pull Konteks & Smart Notebook" & vbCrLf & _
               ChrW(8226) & " Ctrl + Shift + H  ->  Buka Pengatur Hotkey Kustom", vbInformation, "Setup Hotkey Selesai"
    End If
End Sub

Sub HotkeyManager()
    Dim menuPilihan As String
    Dim targetMacro As String
    Dim keyChar As String
    Dim defaultKey As String

    ' 1. Interactive terminal-style menu prompt
    menuPilihan = InputBox( _
        "=== ERZYSH HOTKEY MANAGER ===" & vbCrLf & vbCrLf & _
        "Pilih macro yang ingin dipasangkan hotkey:" & vbCrLf & _
        "1. ErzyshModMenu (Mod Menu HUD Pusat)" & vbCrLf & _
        "2. FormatTabelTeknik (Macro Format Tabel BJ 41)" & vbCrLf & _
        "3. FormatEquationTNR (Auto-LaTeX + Format Equation)" & vbCrLf & _
        "4. SmartIndentOrPasteImageFormat (Indentasi 1 cm / Paste Format Gambar)" & vbCrLf & _
        "5. ConvertLatexMarkdown (Konversi Instan LaTeX)" & vbCrLf & _
        "6. UlangiMacroTerakhir (Repeat Command Terakhir)" & vbCrLf & _
        "7. UlangiMacroBatch (Repeat per Cakupan Halaman)" & vbCrLf & _
        "8. UpdateSemuaNomorDokumen (Update Field Dokumen)" & vbCrLf & _
        "9. AICopilotPolesAkademik (AI Poles Gaya Akademik)" & vbCrLf & _
        "10. CopyFormatGambar (Salin Format Gambar)" & vbCrLf & _
        "11. Ketik manual nama macro lain..." & vbCrLf & vbCrLf & _
        "Ketik angka pilihan (1 - 11):", "Hotkey Manager", "1")

    If Len(Trim$(menuPilihan)) = 0 Then Exit Sub

    Select Case Trim$(menuPilihan)
        Case "1": targetMacro = "ErzyshModMenu": defaultKey = "M"
        Case "2": targetMacro = "FormatTabelTeknik": defaultKey = "T"
        Case "3": targetMacro = "FormatEquationTNR": defaultKey = "E"
        Case "4": targetMacro = "SmartIndentOrPasteImageFormat": defaultKey = "I"
        Case "5": targetMacro = "ConvertLatexMarkdown": defaultKey = "L"
        Case "6": targetMacro = "UlangiMacroTerakhir": defaultKey = "R"
        Case "7": targetMacro = "UlangiMacroBatch": defaultKey = "B"
        Case "8": targetMacro = "UpdateSemuaNomorDokumen": defaultKey = "U"
        Case "9": targetMacro = "AICopilotPolesAkademik": defaultKey = "A"
        Case "10": targetMacro = "CopyFormatGambar": defaultKey = "P"
        Case "11"
            targetMacro = Trim$(InputBox("Ketik nama Sub/Macro yang mau dipasangkan:", "Macro Kustom"))
            If Len(targetMacro) = 0 Then Exit Sub
            defaultKey = "K"
        Case Else
            MsgBox "Pilihan tidak valid!", vbExclamation, "Batal"
            Exit Sub
    End Select

    ' 2. Select hotkey letter (Ctrl + Shift + [Letter])
    keyChar = UCase$(Trim$(InputBox( _
        "Target Macro: " & targetMacro & vbCrLf & _
        "Kombinasi: Ctrl + Shift + [Huruf]" & vbCrLf & vbCrLf & _
        "Masukkan 1 huruf keyboard (A - Z):", "Pilih Tombol", defaultKey)))

    If Len(keyChar) <> 1 Or Asc(keyChar) < 65 Or Asc(keyChar) > 90 Then
        MsgBox "Input harus berupa 1 huruf (A sampai Z)!", vbExclamation, "Batal"
        Exit Sub
    End If

    If keyChar = "C" Or keyChar = "V" Then
        MsgBox "Ctrl+Shift+C dan Ctrl+Shift+V sudah dipakai untuk Copy/Paste Format Lintas Window (SalinFormatPintar / TempelFormatPintar)!", vbExclamation, "Info"
        Exit Sub
    End If

    ' 3. Save binding globally to Normal.dotm
    CustomizationContext = NormalTemplate
    KeyBindings.Add _
        KeyCategory:=wdKeyCategoryMacro, _
        Command:=targetMacro, _
        KeyCode:=BuildKeyCode(wdKeyControl, wdKeyShift, Asc(keyChar))

    MsgBox "BERHASIL!" & vbCrLf & vbCrLf & _
           "Hotkey: [ Ctrl + Shift + " & keyChar & " ]" & vbCrLf & _
           "Menjalankan: " & targetMacro, vbInformation, "Hotkey Terdaftar"
End Sub
