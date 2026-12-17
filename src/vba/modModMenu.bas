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
    lastChoice = GetSettingCached("ModMenu", "LastChoice", "1")

    Dim cloudBadge As String
    If IsErzyshConnected() Then
        Dim cloudUser As String
        cloudUser = GetErzyshUsername()
        cloudBadge = "Connected (@" & IIf(Len(cloudUser) > 0, cloudUser, "Manual") & ")"
    Else
        cloudBadge = "Offline Mode (Belum Login)"
    End If
    
    Dim hudText As String
    hudText = "=================================================" & vbCrLf & _
              "        == ERZYSH VBA TOOLS - MOD MENU HUD ==    " & vbCrLf & _
              "=================================================" & vbCrLf & _
              "Status: " & tierBadge & "  v" & ERZYSH_VERSION & vbCrLf & _
              "Cloud : " & cloudBadge & " | HWID: " & hwid & vbCrLf & _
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
              " 15. Simpan / Copy Style, Lebar & Merge Tabel ke Preset" & vbCrLf & _
              " 16. Terapkan Preset Tabel (Style/Lebar/Merge) / Reset BJ 41" & vbCrLf & _
              " 17. Sisip Tabel Baru dari Preset (Clone Bentuk & Merge)" & vbCrLf & _
              " 18. Atur Lebar Kolom Pintar (Proporsional / Rasio)" & vbCrLf & _
              " 19. Rapikan Alignment Angka (Kanan) & Teks (Kiri)" & vbCrLf & _
              " 20. Nomor Urut Otomatis Kolom 1 (1, 2, 3...)" & vbCrLf & _
              " 21. Urutkan Baris Tabel Cepat (Sortir A-Z / Numerik)" & vbCrLf & _
              " 22. Bersihkan & Utilitas Tabel (Hapus Kosong / Padding / Unmerge)" & vbCrLf & _
              " 23. Set Spasi Tabel Rapat (1.0)" & vbCrLf
              
    hudText = hudText & " [MATEMATIKA & LATEX]" & vbCrLf & _
              " 24. Format Equation TNR/Cambria (Ctrl+Shift+E)" & vbCrLf & _
              " 25. Konversi Instan LaTeX ke Eq (Ctrl+Shift+L)" & vbCrLf & _
              " 26. Nomori Persamaan Tepi Kanan (1.1)" & vbCrLf & _
              " 27. Sejajarkan '=' Equation Multi-Baris" & vbCrLf
              
    hudText = hudText & " [TATA LETAK & TIPOGRAFI]" & vbCrLf & _
              " 28. Indentasi Pintar 1 cm (Ctrl+Shift+I)" & vbCrLf & _
              " 29. Set Margin Skripsi Standard (4-4-3-3 cm)" & vbCrLf & _
              " 30. Set Margin Standard (3-3-3-3 cm)" & vbCrLf & _
              " 31. Rapikan Spasi 1.5 & Format Kotor" & vbCrLf & _
              " 32. Non-Breaking Space Satuan Teknik (kg, MPa, mm)" & vbCrLf
              
    hudText = hudText & " [CAPTION & PENOMORAN]" & vbCrLf & _
              " 33. Pasang Counter BAB Otomatis" & vbCrLf & _
              " 34. Sisip Caption Gambar (Ctrl+Shift+G)" & vbCrLf & _
              " 35. Sisip Caption Tabel" & vbCrLf & _
              " 36. Sisip Caption Persamaan" & vbCrLf & _
              " 37. Sisip Caption Sumber Format Miring" & vbCrLf & _
              " 38. Sisip Rujukan Gambar / Tabel (Cross-ref)" & vbCrLf & _
              " 39. Update Semua Nomor & Daftar Isi (Ctrl+Shift+U)" & vbCrLf
              
    hudText = hudText & " [AI COPILOT - GEMINI 3.5 FLASH LITE]" & vbCrLf & _
              " 40. AI Poles Gaya Bahasa Akademik (Ctrl+Shift+A)" & vbCrLf & _
              " 41. AI Konversi Teks Deskripsi -> Rumus LaTeX" & vbCrLf & _
              " 42. AI Terjemahkan Paragraf Abstrak ID <-> EN" & vbCrLf & _
              " 43. AI Koreksi Tata Bahasa & Ejaan (Proofreader)" & vbCrLf & _
              " 44. AI Generate Abstrak Terstruktur Skripsi" & vbCrLf & _
              " 45. Atur / Perbarui Gemini API Key" & vbCrLf
              
    hudText = hudText & " [SISTEM, LISENSI & UPDATER]" & vbCrLf & _
              " 46. Ulangi Macro Terakhir ala AutoCAD (Ctrl+Shift+R)" & vbCrLf & _
              " 47. Repeat Macro per Cakupan Halaman (Ctrl+Shift+B)" & vbCrLf & _
              " 48. Pasang Semua Hotkey Utama ke Normal.dotm" & vbCrLf & _
              " 49. Cek Update Rilis Terbaru di GitHub" & vbCrLf & _
              " 50. Info Lisensi Perangkat / Status HWID" & vbCrLf & _
              " 51. Restart & Reload Word dengan Aman" & vbCrLf

    hudText = hudText & " [ERZYSH CLOUD SYNC & HELP]" & vbCrLf & _
              " 52. Login / Status Akun Erzysh (Browser OAuth PKCE)" & vbCrLf & _
              " 53. Pull Konteks Akademik & Smart Notebook (Ctrl+Shift+Y)" & vbCrLf & _
              " 54. Sisipkan Catatan Smart Notebook ke Dokumen" & vbCrLf & _
              " 55. Simpan Teks Terpilih ke Smart Notebook Erzysh" & vbCrLf & _
              " 56. AI Draft Paragraf Berbasis Catatan Erzysh" & vbCrLf & _
              " 57. Buka Panduan Interaktif Web (/apps/msword-addins)" & vbCrLf & _
              " [FORMAT GAMBAR]" & vbCrLf & _
              " 58. Copy Format Gambar (Ctrl+Shift+P)" & vbCrLf & _
              " 59. Paste Format Gambar (Ctrl+Shift+I)" & vbCrLf & _
              " 60. Pilih Mode Ukuran Gambar (Width / Height)" & vbCrLf & _
              IIf(tier = "OWNER", " 61. [DEV] Generate Kunci Lisensi untuk User Lain" & vbCrLf, "") & _
              "-------------------------------------------------" & vbCrLf & _
              "Masukkan angka pilihan (1 - " & IIf(tier = "OWNER", "61", "60") & "):"

    Dim pilihan As String
    pilihan = InputBox(hudText, "Erzysh Mod Menu HUD", lastChoice)
    Dim trimmedChoice As String
    trimmedChoice = Trim$(pilihan)
    If Len(trimmedChoice) = 0 Then Exit Sub

    SaveSettingCached "ModMenu", "LastChoice", trimmedChoice
    If trimmedChoice <> "46" And trimmedChoice <> "47" Then
        CatatMacroTerakhir "ErzyshModMenu"
    End If

    Select Case trimmedChoice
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
        Case "17": SisipCloneTabelPreset
        Case "18": DistribusiKolomProporsional
        Case "19": RapikanAlignmentAngkaTabel
        Case "20": NomorOtomatisKolomTabel
        Case "21": SortirTabelCepat
        Case "22": BersihkanDanGabungSelTabel
        Case "23": SetSpasiTabel10
        
        ' Matematika
        Case "24": FormatEquationTNR
        Case "25": ConvertLatexMarkdown
        Case "26": NomoriPersamaanTepiKanan
        Case "27": SejajarkanTandaSamaDenganEquation
        
        ' Tipografi
        Case "28": FormatIndentasiPintar
        Case "29": SetMarginSkripsiStandard
        Case "30": SetMarginStandard3333
        Case "31": RapikanSpasiDanFormat
        Case "32": NonBreakingSpaceSatuanTeknik
        
        ' Caption
        Case "33": PasangCounterBab
        Case "34": SisipCaptionGambar
        Case "35": SisipCaptionTabel
        Case "36": SisipCaptionPersamaan
        Case "37": SisipCaptionSumber
        Case "38": SisipCrossReferenceGambar
        Case "39": UpdateSemuaNomorDokumen
        
        ' AI Copilot
        Case "40": AICopilotPolesAkademik
        Case "41": AICopilotTeksKeLatex
        Case "42": AICopilotTerjemahkanAbstrak
        Case "43": AICopilotPeriksaTataBahasa
        Case "44": AICopilotGenerateAbstrak
        Case "45": AICopilotAturApiKey
        
        ' Sistem & Update
        Case "46": UlangiMacroTerakhir
        Case "47": UlangiMacroBatch
        Case "48": PasangSemuaHotkeySekaligus
        Case "49": CekUpdateGitHubManual
        Case "50": TampilkanStatusLisensi
        Case "51": ReloadWordAddin

        ' Erzysh Cloud Sync & Help
        Case "52": ErzyshAccountAction
        Case "53": ErzyshSyncPullContext
        Case "54": ErzyshInsertNoteToDoc
        Case "55": ErzyshSaveSelectionToNote
        Case "56": ErzyshAIDraftFromNote
        Case "57": OpenErzyshWordHelp

        ' Format Gambar
        Case "58": CopyFormatGambar
        Case "59": PasteFormatGambar
        Case "60": AturModeUkuranGambar

        Case "61"
            If tier = "OWNER" Then
                ErzyshGenerateLicenseForUser
            Else
                MsgBox "Pilihan tidak valid!", vbExclamation, "Erzysh Mod Menu"
            End If
            
        Case Else
            MsgBox "Pilihan tidak valid!", vbExclamation, "Erzysh Mod Menu"
    End Select
End Sub
