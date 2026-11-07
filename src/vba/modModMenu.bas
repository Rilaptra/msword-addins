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
              
    hudText = hudText & " [TEMPLATE & DOKUMEN]" & vbCrLf & _
              "  1. Template Skripsi Lengkap (Cover s/d Bab V)" & vbCrLf & _
              "  2. Buat Halaman Cover Skripsi Standar" & vbCrLf & _
              "  3. Buat Lembar Pengesahan Pembimbing/Penguji" & vbCrLf & _
              "  4. Sisip Daftar Isi Otomatis" & vbCrLf
              
    hudText = hudText & " [STYLE & HEADING]" & vbCrLf & _
              "  5. Format Heading 1 (BAB I - TNR 14pt Bold Center)" & vbCrLf & _
              "  6. Format Heading 2 (Sub-bab 1.1 - TNR 12pt Bold Left)" & vbCrLf & _
              "  7. Format Heading 3 (Sub-sub-bab 1.1.1 - Italic)" & vbCrLf & _
              "  8. Standarisasi Style Dokumen (TNR 12pt Justify 1.5)" & vbCrLf
              
    hudText = hudText & " [TABEL & DATA]" & vbCrLf & _
              "  9. Format Tabel Teknik BJ 41  (Ctrl+Shift+T)" & vbCrLf & _
              " 10. Format Tabel Akademik APA 7th Edition" & vbCrLf & _
              " 11. Kunci Baris Tabel (Cegah Terpotong Halaman)" & vbCrLf & _
              " 12. AutoFit Tabel Lebar Halaman (100% Margin)" & vbCrLf & _
              " 13. Tambah Shading Zebra Baris Tabel" & vbCrLf
              
    hudText = hudText & " [MATEMATIKA & LATEX]" & vbCrLf & _
              " 14. Format Equation TNR/Cambria (Ctrl+Shift+E)" & vbCrLf & _
              " 15. Konversi Instan LaTeX ke Eq (Ctrl+Shift+L)" & vbCrLf & _
              " 16. Nomori Persamaan Tepi Kanan (1.1)" & vbCrLf
              
    hudText = hudText & " [TATA LETAK & TIPOGRAFI]" & vbCrLf & _
              " 17. Indentasi Pintar 1 cm (Ctrl+Shift+I)" & vbCrLf & _
              " 18. Set Margin Skripsi Standard (4-4-3-3 cm)" & vbCrLf & _
              " 19. Set Margin Standard (3-3-3-3 cm)" & vbCrLf & _
              " 20. Rapikan Spasi 1.5 & Format Kotor" & vbCrLf & _
              " 21. Non-Breaking Space Satuan Teknik (kg, MPa, mm)" & vbCrLf
              
    hudText = hudText & " [CAPTION & PENOMORAN]" & vbCrLf & _
              " 22. Pasang Counter BAB Otomatis" & vbCrLf & _
              " 23. Sisip Caption Gambar (Ctrl+Shift+C)" & vbCrLf & _
              " 24. Sisip Caption Tabel" & vbCrLf & _
              " 25. Sisip Caption Persamaan" & vbCrLf & _
              " 26. Sisip Caption Sumber Format Miring" & vbCrLf & _
              " 27. Sisip Rujukan Gambar / Tabel (Cross-ref)" & vbCrLf & _
              " 28. Update Semua Nomor & Daftar Isi (Ctrl+Shift+U)" & vbCrLf
              
    hudText = hudText & " [AI COPILOT - GEMINI 3.5 FLASH LITE]" & vbCrLf & _
              " 29. AI Poles Gaya Bahasa Akademik (Ctrl+Shift+A)" & vbCrLf & _
              " 30. AI Konversi Teks Deskripsi -> Rumus LaTeX" & vbCrLf & _
              " 31. AI Terjemahkan Paragraf Abstrak ID <-> EN" & vbCrLf & _
              " 32. AI Koreksi Tata Bahasa & Ejaan (Proofreader)" & vbCrLf & _
              " 33. AI Generate Abstrak Terstruktur Skripsi" & vbCrLf & _
              " 34. Atur / Perbarui Gemini API Key" & vbCrLf
              
    hudText = hudText & " [SISTEM, LISENSI & UPDATER]" & vbCrLf & _
              " 35. Ulangi Macro Terakhir ala AutoCAD (Ctrl+Shift+R)" & vbCrLf & _
              " 36. Pasang Semua Hotkey Utama ke Normal.dotm" & vbCrLf & _
              " 37. Cek Update Rilis Terbaru di GitHub" & vbCrLf & _
              " 38. Info Lisensi Perangkat / Status HWID" & vbCrLf & _
              IIf(tier = "OWNER", " 39. [DEV] Generate Kunci Lisensi untuk User Lain" & vbCrLf, "") & _
              "-------------------------------------------------" & vbCrLf & _
              "Masukkan angka pilihan (1 - " & IIf(tier = "OWNER", "39", "38") & "):"

    Dim pilihan As String
    pilihan = InputBox(hudText, "Erzysh Mod Menu HUD", lastChoice)
    If Len(Trim$(pilihan)) = 0 Then Exit Sub

    SaveSetting "ErzyshVBA", "ModMenu", "LastChoice", Trim$(pilihan)
    CatatMacroTerakhir "ErzyshModMenu"

    Select Case Trim$(pilihan)
        ' Template
        Case "1": BuatTemplateSkripsiLengkap
        Case "2": BuatCoverSkripsi
        Case "3": BuatHalamanPengesahan
        Case "4": BuatDaftarIsiOtomatis
        
        ' Style & Heading
        Case "5": FormatHeading1Bab
        Case "6": FormatHeading2SubBab
        Case "7": FormatHeading3SubSubBab
        Case "8": StandarisasiSemuaStyleDokumen
        
        ' Tabel
        Case "9": FormatTabelTeknik
        Case "10": FormatTabelAPA
        Case "11": KunciBarisTabel
        Case "12": AutoFitTabelLebarHalaman
        Case "13": TambahZebraShadingTabel
        
        ' Matematika
        Case "14": FormatEquationTNR
        Case "15": ConvertLatexMarkdown
        Case "16": NomoriPersamaanTepiKanan
        
        ' Tipografi
        Case "17": FormatIndentasiPintar
        Case "18": SetMarginSkripsiStandard
        Case "19": SetMarginStandard3333
        Case "20": RapikanSpasiDanFormat
        Case "21": NonBreakingSpaceSatuanTeknik
        
        ' Caption
        Case "22": PasangCounterBab
        Case "23": SisipCaptionGambar
        Case "24": SisipCaptionTabel
        Case "25": SisipCaptionPersamaan
        Case "26": SisipCaptionSumber
        Case "27": SisipCrossReferenceGambar
        Case "28": UpdateSemuaNomorDokumen
        
        ' AI Copilot
        Case "29": AICopilotPolesAkademik
        Case "30": AICopilotTeksKeLatex
        Case "31": AICopilotTerjemahkanAbstrak
        Case "32": AICopilotPeriksaTataBahasa
        Case "33": AICopilotGenerateAbstrak
        Case "34": AICopilotAturApiKey
        
        ' Sistem & Update
        Case "35": UlangiMacroTerakhir
        Case "36": PasangSemuaHotkeySekaligus
        Case "37": CekUpdateGitHubManual
        Case "38": TampilkanStatusLisensi
        Case "39"
            If tier = "OWNER" Then
                ErzyshGenerateLicenseForUser
            Else
                MsgBox "Pilihan tidak valid!", vbExclamation, "Erzysh Mod Menu"
            End If
            
        Case Else
            MsgBox "Pilihan tidak valid!", vbExclamation, "Erzysh Mod Menu"
    End Select
End Sub
