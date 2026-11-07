Attribute VB_Name = "modModMenu"
Option Explicit

' ==============================================================================
'  ERZYSH MOD MENU HUD - CENTRAL DASHBOARD
'  An interactive terminal/gaming-style Mod Menu HUD providing instant access
'  to all formatting tools, AI Copilot, system updates, and licensing.
' ==============================================================================

Sub ErzyshModMenu()
    InitSecurityContext
    Dim tier As String
    tier = GetLicenseTier()
    
    Dim hwid As String
    hwid = GetLocalHWID()
    
    Dim tierBadge As String
    Select Case tier
        Case "OWNER": tierBadge = "[OWNER/DEV - Rilaptra]"
        Case "PRO": tierBadge = "[PRO LICENSE]"
        Case Else: tierBadge = "[COMMUNITY EDITION]"
    End Select
    
    Dim lastChoice As String
    lastChoice = GetSetting("ErzyshVBA", "ModMenu", "LastChoice", "1")
    
    Dim hudText As String
    hudText = "=================================================" & vbCrLf & _
              "        == ERZYSH VBA TOOLS - MOD MENU HUD ==    " & vbCrLf & _
              "=================================================" & vbCrLf & _
              "Status: " & tierBadge & "  v" & ERZYSH_VERSION & vbCrLf & _
              "HWID: " & hwid & vbCrLf & _
              "-------------------------------------------------" & vbCrLf
              
    hudText = hudText & " [TABEL & DATA]" & vbCrLf & _
              "  1. Format Tabel Teknik BJ 41  (Ctrl+Shift+T)" & vbCrLf & _
              "  2. Format Tabel Akademik APA 7th Edition" & vbCrLf & _
              "  3. Kunci Baris Tabel (Cegah Terpotong Halaman)" & vbCrLf & _
              "  4. AutoFit Tabel Lebar Halaman (100% Margin)" & vbCrLf & _
              "  5. Tambah Shading Zebra Baris Tabel" & vbCrLf
              
    hudText = hudText & " [MATEMATIKA & LATEX]" & vbCrLf & _
              "  6. Format Equation TNR/Cambria (Ctrl+Shift+E)" & vbCrLf & _
              "  7. Konversi Instan LaTeX ke Eq (Ctrl+Shift+L)" & vbCrLf & _
              "  8. Nomori Persamaan Tepi Kanan (1.1)" & vbCrLf
              
    hudText = hudText & " [TATA LETAK & TIPOGRAFI]" & vbCrLf & _
              "  9. Indentasi Pintar 1 cm (Ctrl+Shift+I)" & vbCrLf & _
              " 10. Set Margin Skripsi Standard (4-4-3-3 cm)" & vbCrLf & _
              " 11. Rapikan Spasi 1.5 & Format Kotor" & vbCrLf & _
              " 12. Non-Breaking Space Satuan Teknik" & vbCrLf
              
    hudText = hudText & " [CAPTION & PENOMORAN]" & vbCrLf & _
              " 13. Pasang Counter BAB Otomatis" & vbCrLf & _
              " 14. Sisip Caption Gambar (Ctrl+Shift+C)" & vbCrLf & _
              " 15. Sisip Caption Tabel" & vbCrLf & _
              " 16. Sisip Caption Sumber Format Miring" & vbCrLf & _
              " 17. Update Semua Nomor & Daftar Isi (Ctrl+Shift+U)" & vbCrLf
              
    hudText = hudText & " [AI COPILOT - GEMINI 3.5 FLASH LITE]" & vbCrLf & _
              " 18. AI Poles Gaya Bahasa Akademik (Ctrl+Shift+A)" & vbCrLf & _
              " 19. AI Konversi Teks Deskripsi -> Rumus LaTeX" & vbCrLf & _
              " 20. AI Terjemahkan Paragraf Abstrak ID <-> EN" & vbCrLf & _
              " 21. Atur / Perbarui Gemini API Key" & vbCrLf
              
    hudText = hudText & " [SISTEM, LISENSI & UPDATER]" & vbCrLf & _
              " 22. Ulangi Macro Terakhir ala AutoCAD (Ctrl+Shift+R)" & vbCrLf & _
              " 23. Pasang Semua Hotkey Utama ke Normal.dotm" & vbCrLf & _
              " 24. Cek Update Rilis Terbaru di GitHub" & vbCrLf & _
              " 25. Info Lisensi Perangkat / Aktivasi Pro" & vbCrLf & _
              IIf(tier = "OWNER", " 26. [DEV] Generate Kunci Lisensi untuk User Lain" & vbCrLf, "") & _
              "-------------------------------------------------" & vbCrLf & _
              "Masukkan angka pilihan (1 - " & IIf(tier = "OWNER", "26", "25") & "):"

    Dim pilihan As String
    pilihan = InputBox(hudText, "Erzysh Mod Menu HUD", lastChoice)
    If Len(Trim$(pilihan)) = 0 Then Exit Sub

    SaveSetting "ErzyshVBA", "ModMenu", "LastChoice", Trim$(pilihan)
    CatatMacroTerakhir "ErzyshModMenu"

    Select Case Trim$(pilihan)
        ' Tabel
        Case "1": FormatTabelTeknik
        Case "2": FormatTabelAPA
        Case "3": KunciBarisTabel
        Case "4": AutoFitTabelLebarHalaman
        Case "5": TambahZebraShadingTabel
        
        ' Matematika
        Case "6": FormatEquationTNR
        Case "7": ConvertLatexMarkdown
        Case "8": NomoriPersamaanTepiKanan
        
        ' Tipografi
        Case "9": FormatIndentasiPintar
        Case "10": SetMarginSkripsiStandard
        Case "11": RapikanSpasiDanFormat
        Case "12": NonBreakingSpaceSatuanTeknik
        
        ' Caption
        Case "13": PasangCounterBab
        Case "14": SisipCaptionGambar
        Case "15": SisipCaptionTabel
        Case "16": SisipCaptionSumber
        Case "17": UpdateSemuaNomorDokumen
        
        ' AI Copilot
        Case "18": AICopilotPolesAkademik
        Case "19": AICopilotTeksKeLatex
        Case "20": AICopilotTerjemahkanAbstrak
        Case "21": AICopilotAturApiKey
        
        ' Sistem & Update
        Case "22": UlangiMacroTerakhir
        Case "23": PasangSemuaHotkeySekaligus
        Case "24": CekUpdateGitHubManual
        Case "25": TampilkanStatusLisensi
        Case "26"
            If tier = "OWNER" Then
                ErzyshGenerateLicenseForUser
            Else
                MsgBox "Pilihan tidak valid!", vbExclamation, "Erzysh Mod Menu"
            End If
            
        Case Else
            MsgBox "Pilihan tidak valid!", vbExclamation, "Erzysh Mod Menu"
    End Select
End Sub
