Attribute VB_Name = "modHotkeys"
Option Explicit

' ==============================================================================
'  ERZYSH HOTKEY MANAGER & AUTO-BINDER
'  Configures global keyboard shortcuts across Word (NormalTemplate).
' ==============================================================================

Sub PasangSemuaHotkeySekaligus()
    ' One-click setup: Automatically binds all main macros instantly
    CustomizationContext = NormalTemplate

    ' 1. Format Tabel BJ 41 -> Ctrl + Shift + T
    KeyBindings.Add wdKeyCategoryMacro, "FormatTabelTeknik", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyT)

    ' 2. Format Equation (+ Auto LaTeX) -> Ctrl + Shift + E
    KeyBindings.Add wdKeyCategoryMacro, "FormatEquationTNR", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyE)

    ' 3. Konversi Instan LaTeX Tanpa Prompt -> Ctrl + Shift + L
    KeyBindings.Add wdKeyCategoryMacro, "ConvertLatexMarkdown", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyL)

    ' 4. Format Indentasi Pintar -> Ctrl + Shift + I
    KeyBindings.Add wdKeyCategoryMacro, "FormatIndentasiPintar", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyI)

    ' 5. Repeat Macro Terakhir (Ala AutoCAD) -> Ctrl + Shift + R
    KeyBindings.Add wdKeyCategoryMacro, "UlangiMacroTerakhir", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyR)

    ' 6. Erzysh Mod Menu HUD -> Ctrl + Shift + M
    KeyBindings.Add wdKeyCategoryMacro, "ErzyshModMenu", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyM)

    ' 7. Sisip Caption Gambar -> Ctrl + Shift + C
    KeyBindings.Add wdKeyCategoryMacro, "SisipCaptionGambar", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyC)

    ' 8. Update Semua Nomor & Field -> Ctrl + Shift + U
    KeyBindings.Add wdKeyCategoryMacro, "UpdateSemuaNomorDokumen", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyU)

    ' 9. AI Copilot Poles Akademik -> Ctrl + Shift + A
    KeyBindings.Add wdKeyCategoryMacro, "AICopilotPolesAkademik", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyA)

    ' 10. Hotkey Manager Menu -> Ctrl + Shift + H
    KeyBindings.Add wdKeyCategoryMacro, "HotkeyManager", _
        BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyH)

    MsgBox "SEMUA HOTKEY ERZYSH BERHASIL DIAKTIFKAN!" & vbCrLf & vbCrLf & _
           ChrW(8226) & " Ctrl + Shift + M  ->  Buka Erzysh Mod Menu HUD" & vbCrLf & _
           ChrW(8226) & " Ctrl + Shift + T  ->  Format Tabel BJ 41" & vbCrLf & _
           ChrW(8226) & " Ctrl + Shift + E  ->  Format Equation (TNR/Cambria & Inline/Display)" & vbCrLf & _
           ChrW(8226) & " Ctrl + Shift + L  ->  Konversi Instan LaTeX ke Equation" & vbCrLf & _
           ChrW(8226) & " Ctrl + Shift + I  ->  Format Indentasi Pintar (List=1cm, Paragraf=1cm)" & vbCrLf & _
           ChrW(8226) & " Ctrl + Shift + R  ->  Repeat Macro Terakhir ala AutoCAD (Tanpa Prompt)" & vbCrLf & _
           ChrW(8226) & " Ctrl + Shift + C  ->  Sisip Caption Gambar Otomatis" & vbCrLf & _
           ChrW(8226) & " Ctrl + Shift + U  ->  Perbarui Semua Nomor & Field Dokumen" & vbCrLf & _
           ChrW(8226) & " Ctrl + Shift + A  ->  AI Copilot: Poles Gaya Bahasa Akademik" & vbCrLf & _
           ChrW(8226) & " Ctrl + Shift + H  ->  Buka Pengatur Hotkey Kustom", vbInformation, "Setup Hotkey Selesai"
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
        "4. FormatIndentasiPintar (Macro Indentasi 1 cm)" & vbCrLf & _
        "5. ConvertLatexMarkdown (Konversi Instan LaTeX)" & vbCrLf & _
        "6. UlangiMacroTerakhir (Repeat Command Terakhir)" & vbCrLf & _
        "7. UpdateSemuaNomorDokumen (Update Field Dokumen)" & vbCrLf & _
        "8. AICopilotPolesAkademik (AI Poles Gaya Akademik)" & vbCrLf & _
        "9. Ketik manual nama macro lain..." & vbCrLf & vbCrLf & _
        "Ketik angka pilihan (1 - 9):", "Hotkey Manager", "1")

    If Len(Trim$(menuPilihan)) = 0 Then Exit Sub

    Select Case Trim$(menuPilihan)
        Case "1": targetMacro = "ErzyshModMenu": defaultKey = "M"
        Case "2": targetMacro = "FormatTabelTeknik": defaultKey = "T"
        Case "3": targetMacro = "FormatEquationTNR": defaultKey = "E"
        Case "4": targetMacro = "FormatIndentasiPintar": defaultKey = "I"
        Case "5": targetMacro = "ConvertLatexMarkdown": defaultKey = "L"
        Case "6": targetMacro = "UlangiMacroTerakhir": defaultKey = "R"
        Case "7": targetMacro = "UpdateSemuaNomorDokumen": defaultKey = "U"
        Case "8": targetMacro = "AICopilotPolesAkademik": defaultKey = "A"
        Case "9"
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
