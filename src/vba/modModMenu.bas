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
              " 13. Tambah Shading Zebra Baris Tabel" & vbCrLf & _
              " 14. Ganti Warna Header Tabel (Preset / HEX)" & vbCrLf & _
              " 15. Simpan / Copy Style Tabel ke Preset" & vbCrLf & _
              " 16. Terapkan Preset Tabel / Reset BJ 41" & vbCrLf
              
    hudText = hudText & " [MATEMATIKA & LATEX]" & vbCrLf & _
              " 17. Format Equation TNR/Cambria (Ctrl+Shift+E)" & vbCrLf & _
              " 18. Konversi Instan LaTeX ke Eq (Ctrl+Shift+L)" & vbCrLf & _
              " 19. Nomori Persamaan Tepi Kanan (1.1)" & vbCrLf
              
    hudText = hudText & " [TATA LETAK & TIPOGRAFI]" & vbCrLf & _
              " 20. Indentasi Pintar 1 cm (Ctrl+Shift+I)" & vbCrLf & _
              " 21. Set Margin Skripsi Standard (4-4-3-3 cm)" & vbCrLf & _
              " 22. Set Margin Standard (3-3-3-3 cm)" & vbCrLf & _
              " 23. Rapikan Spasi 1.5 & Format Kotor" & vbCrLf & _
              " 24. Non-Breaking Space Satuan Teknik (kg, MPa, mm)" & vbCrLf
              
    hudText = hudText & " [CAPTION & PENOMORAN]" & vbCrLf & _
              " 25. Pasang Counter BAB Otomatis" & vbCrLf & _
              " 26. Sisip Caption Gambar (Ctrl+Shift+C)" & vbCrLf & _
              " 27. Sisip Caption Tabel" & vbCrLf & _
              " 28. Sisip Caption Persamaan" & vbCrLf & _
              " 29. Sisip Caption Sumber Format Miring" & vbCrLf & _
              " 30. Sisip Rujukan Gambar / Tabel (Cross-ref)" & vbCrLf & _
              " 31. Update Semua Nomor & Daftar Isi (Ctrl+Shift+U)" & vbCrLf
              
    hudText = hudText & " [AI COPILOT - GEMINI 3.5 FLASH LITE]" & vbCrLf & _
              " 32. AI Poles Gaya Bahasa Akademik (Ctrl+Shift+A)" & vbCrLf & _
              " 33. AI Konversi Teks Deskripsi -> Rumus LaTeX" & vbCrLf & _
              " 34. AI Terjemahkan Paragraf Abstrak ID <-> EN" & vbCrLf & _
              " 35. AI Koreksi Tata Bahasa & Ejaan (Proofreader)" & vbCrLf & _
              " 36. AI Generate Abstrak Terstruktur Skripsi" & vbCrLf & _
              " 37. Atur / Perbarui Gemini API Key" & vbCrLf
              
    hudText = hudText & " [SISTEM, LISENSI & UPDATER]" & vbCrLf & _
              " 38. Ulangi Macro Terakhir ala AutoCAD (Ctrl+Shift+R)" & vbCrLf & _
              " 39. Repeat Macro per Cakupan Halaman (Ctrl+Shift+B)" & vbCrLf & _
              " 40. Pasang Semua Hotkey Utama ke Normal.dotm" & vbCrLf & _
              " 41. Cek Update Rilis Terbaru di GitHub" & vbCrLf & _
              " 42. Info Lisensi Perangkat / Status HWID" & vbCrLf & _
              IIf(tier = "OWNER", " 43. [DEV] Generate Kunci Lisensi untuk User Lain" & vbCrLf, "") & _
              "-------------------------------------------------" & vbCrLf & _
              "Masukkan angka pilihan (1 - " & IIf(tier = "OWNER", "43", "42") & "):"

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
        Case "14": UbahWarnaHeaderTabel
        Case "15": SimpanPresetTabel
        Case "16": TerapkanPresetTabel
        
        ' Matematika
        Case "17": FormatEquationTNR
        Case "18": ConvertLatexMarkdown
        Case "19": NomoriPersamaanTepiKanan
        
        ' Tipografi
        Case "20": FormatIndentasiPintar
        Case "21": SetMarginSkripsiStandard
        Case "22": SetMarginStandard3333
        Case "23": RapikanSpasiDanFormat
        Case "24": NonBreakingSpaceSatuanTeknik
        
        ' Caption
        Case "25": PasangCounterBab
        Case "26": SisipCaptionGambar
        Case "27": SisipCaptionTabel
        Case "28": SisipCaptionPersamaan
        Case "29": SisipCaptionSumber
        Case "30": SisipCrossReferenceGambar
        Case "31": UpdateSemuaNomorDokumen
        
        ' AI Copilot
        Case "32": AICopilotPolesAkademik
        Case "33": AICopilotTeksKeLatex
        Case "34": AICopilotTerjemahkanAbstrak
        Case "35": AICopilotPeriksaTataBahasa
        Case "36": AICopilotGenerateAbstrak
        Case "37": AICopilotAturApiKey
        
        ' Sistem & Update
        Case "38": UlangiMacroTerakhir
        Case "39": UlangiMacroBatch
        Case "40": PasangSemuaHotkeySekaligus
        Case "41": CekUpdateGitHubManual
        Case "42": TampilkanStatusLisensi
        Case "43"
            If tier = "OWNER" Then
                ErzyshGenerateLicenseForUser
            Else
                MsgBox "Pilihan tidak valid!", vbExclamation, "Erzysh Mod Menu"
            End If
            
        Case Else
            MsgBox "Pilihan tidak valid!", vbExclamation, "Erzysh Mod Menu"
    End Select
End Sub
