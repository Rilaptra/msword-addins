Attribute VB_Name = "modTables"
Option Explicit

' ==============================================================================
'  ERZYSH TABLE ENGINEERING & FORMATTING SUITE
'  Provides BJ 41 Technical table styling, APA 7th academic formatting,
'  anti-split row protection, and page-break border intelligence.
' ==============================================================================

' ==============================================================================
' 1. FORMAT TABEL TEKNIK (BJ 41)
' ==============================================================================
Sub FormatTabelTeknik()
    ' Validate if selection is inside a table
    If Not Selection.Information(wdWithInTable) Then
        If Not isSilentExecution Then
            MsgBox "Kursor harus berada di dalam tabel!", vbExclamation, "Peringatan Format Tabel"
        End If
        Exit Sub
    End If

    ' Retrieve previously saved preferences from registry (persists across sessions)
    Dim savedFontSize As String
    Dim savedAlign As String
    Dim savedLineSpacing As String
    savedFontSize = GetSetting("ErzyshVBA", "TableFormat", "FontSize", "11")
    savedAlign = GetSetting("ErzyshVBA", "TableFormat", "Alignment", "C")
    savedLineSpacing = GetSetting("ErzyshVBA", "TableFormat", "LineSpacing", "1.5")

    Dim tableFontSize As Single
    Dim alignKey As String
    Dim lineSpacingKey As String

    If isRepeatExecution Then
        ' Mode Repeat (Ctrl+Shift+R): Langsung pakai setting terakhir tanpa pop-up!
        If IsNumeric(savedFontSize) Then
            tableFontSize = CSng(savedFontSize)
        Else
            tableFontSize = 11
        End If
        If tableFontSize <= 0 Or tableFontSize > 100 Then tableFontSize = 11
        alignKey = savedAlign
        lineSpacingKey = savedLineSpacing
    Else
        ' Mode Normal: Tampilkan InputBox
        ' 1. Prompt for Font Size
        Dim inputSize As String
        inputSize = InputBox("Ukuran Font Tabel (Enter untuk default " & savedFontSize & " pt):", "Ukuran Font", savedFontSize)
        If StrPtr(inputSize) = 0 Then Exit Sub ' Cancel pressed
        If Len(Trim$(inputSize)) = 0 Or Not IsNumeric(inputSize) Then
            inputSize = savedFontSize
        End If
        tableFontSize = CSng(inputSize)
        If tableFontSize <= 0 Or tableFontSize > 100 Then tableFontSize = 11
        SaveSetting "ErzyshVBA", "TableFormat", "FontSize", CStr(tableFontSize)

        ' 2. Prompt for Alignment (C = Center, J = Justify, L = Left, K = Keep/Tetap)
        Dim inputAlign As String
        inputAlign = InputBox("Perataan Teks Isi Tabel:" & vbCrLf & _
                              "C = Center (Tengah)" & vbCrLf & _
                              "J = Justify (Rata Kiri-Kanan)" & vbCrLf & _
                              "L = Left (Rata Kiri)" & vbCrLf & _
                              "K = Keep (Pertahankan perataan saat ini)" & vbCrLf & vbCrLf & _
                              "Pilihan saat ini (Enter untuk pakai nilai terakhir):", "Alignment Teks", savedAlign)
        If StrPtr(inputAlign) = 0 Then Exit Sub ' Cancel pressed

        alignKey = UCase$(Left$(Trim$(inputAlign), 1))
        If InStr("CJLK", alignKey) = 0 Or Len(alignKey) = 0 Then alignKey = savedAlign
        SaveSetting "ErzyshVBA", "TableFormat", "Alignment", alignKey

        ' 3. Prompt for Line Spacing (1.5 = Spasi 1.5, 1.0 = Spasi Tunggal, 1.15 = Spasi 1.15, K = Keep)
        Dim inputSpacing As String
        inputSpacing = InputBox("Spasi Baris / Line Spacing Tabel:" & vbCrLf & _
                                "1.5  = Spasi 1.5 (Rekomendasi Skripsi & Laporan)" & vbCrLf & _
                                "1.0  = Spasi 1.0 (Single / Rapat)" & vbCrLf & _
                                "1.15 = Spasi 1.15" & vbCrLf & _
                                "K    = Keep (Pertahankan spasi saat ini)" & vbCrLf & vbCrLf & _
                                "Pilihan saat ini (Enter untuk default " & savedLineSpacing & "):", "Line Spacing Tabel", savedLineSpacing)
        If StrPtr(inputSpacing) = 0 Then Exit Sub ' Cancel pressed

        lineSpacingKey = Trim$(inputSpacing)
        If Len(lineSpacingKey) = 0 Then lineSpacingKey = savedLineSpacing
        SaveSetting "ErzyshVBA", "TableFormat", "LineSpacing", lineSpacingKey
    End If

    ' Catat sebagai macro terakhir yang dijalankan
    CatatMacroTerakhir "FormatTabelTeknik"

    Dim tbl As Table
    Set tbl = Selection.Tables(1)

    ' ==============================================================================
    ' OPTIMASI KECEPATAN TINGGI (Zero-Flicker, Direct Object Range, No UI Lag)
    ' ==============================================================================
    Dim origScreenUpdating As Boolean, origPagination As Boolean
    origScreenUpdating = Application.ScreenUpdating
    origPagination = Options.Pagination
    Application.ScreenUpdating = False
    Options.Pagination = False

    Dim undoRec As UndoRecord
    Dim ownUndo As Boolean
    Set undoRec = Application.UndoRecord
    ownUndo = Not undoRec.IsRecordingCustomRecord
    If ownUndo Then
        undoRec.StartCustomRecord "Format Tabel Teknik (BJ 41)"
    End If

    On Error Resume Next

    ' 1. Pengaturan Container & Padding Cepat (Langsung pada objek Table tanpa loop cell)
    tbl.Rows.Alignment = wdAlignRowCenter
    tbl.Rows.AllowBreakAcrossPages = False
    tbl.TopPadding = CentimetersToPoints(0.12)
    tbl.BottomPadding = CentimetersToPoints(0.12)
    tbl.LeftPadding = CentimetersToPoints(0.18)
    tbl.RightPadding = CentimetersToPoints(0.18)

    ' 2. Format Body Tabel (Langsung via tbl.Range tanpa .Select!)
    tbl.Borders.Enable = False
    With tbl.Range
        .Shading.BackgroundPatternColor = wdColorAutomatic
        .ParagraphFormat.Shading.BackgroundPatternColor = wdColorAutomatic
        .Font.Size = tableFontSize
        .Cells.VerticalAlignment = wdCellAlignVerticalCenter

        ' Apply horizontal alignment
        Select Case alignKey
            Case "J": .ParagraphFormat.Alignment = wdAlignParagraphJustify
            Case "C": .ParagraphFormat.Alignment = wdAlignParagraphCenter
            Case "L": .ParagraphFormat.Alignment = wdAlignParagraphLeft
            ' Case "K": Pertahankan alignment saat ini
        End Select

        ' Apply line spacing (Default 1.5 baris)
        Select Case Replace(lineSpacingKey, ",", ".")
            Case "1.5"
                .ParagraphFormat.LineSpacingRule = wdLineSpace1pt5
                .ParagraphFormat.SpaceBefore = 0
                .ParagraphFormat.SpaceAfter = 0
            Case "1.0", "1"
                .ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
                .ParagraphFormat.SpaceBefore = 0
                .ParagraphFormat.SpaceAfter = 0
            Case "1.15"
                .ParagraphFormat.LineSpacingRule = wdLineSpaceMultiple
                .ParagraphFormat.LineSpacing = LinesToPoints(1.15)
                .ParagraphFormat.SpaceBefore = 0
                .ParagraphFormat.SpaceAfter = 0
            Case "2.0", "2"
                .ParagraphFormat.LineSpacingRule = wdLineSpaceDouble
                .ParagraphFormat.SpaceBefore = 0
                .ParagraphFormat.SpaceAfter = 0
        End Select
    End With

    ' 3. Format Header Row (Baris 1) langsung via tbl.Rows(1).Range
    Dim savedHeaderHex As String, savedHeaderFgHex As String
    savedHeaderHex = GetSetting("ErzyshVBA", "TableFormat", "HeaderColor", "E0C679")
    savedHeaderFgHex = GetSetting("ErzyshVBA", "TableFormat", "HeaderFontColor", "000000")

    With tbl.Rows(1)
        .HeadingFormat = True
        .Range.Shading.BackgroundPatternColor = HexToLongColor(savedHeaderHex, RGB(224, 198, 121))
        If UCase$(Trim$(savedHeaderFgHex)) = "AUTO" Then
            .Range.Font.Color = wdColorAutomatic
        Else
            .Range.Font.Color = HexToLongColor(savedHeaderFgHex, RGB(0, 0, 0))
        End If
        .Range.Font.Bold = True
        .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
        
        Select Case Replace(lineSpacingKey, ",", ".")
            Case "1.5"
                .Range.ParagraphFormat.LineSpacingRule = wdLineSpace1pt5
                .Range.ParagraphFormat.SpaceBefore = 0
                .Range.ParagraphFormat.SpaceAfter = 0
            Case "1.0", "1"
                .Range.ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
                .Range.ParagraphFormat.SpaceBefore = 0
                .Range.ParagraphFormat.SpaceAfter = 0
            Case "1.15"
                .Range.ParagraphFormat.LineSpacingRule = wdLineSpaceMultiple
                .Range.ParagraphFormat.LineSpacing = LinesToPoints(1.15)
                .Range.ParagraphFormat.SpaceBefore = 0
                .Range.ParagraphFormat.SpaceAfter = 0
        End Select

        .Borders(wdBorderTop).LineStyle = wdLineStyleSingle
        .Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
    End With

    ' 4. AutoFit Content
    tbl.AutoFitBehavior wdAutoFitContent

    ' 5. Deteksi Page Split Cerdas (Instant Fast-Path: Lewati scan jika 1 halaman)
    Dim totalRows As Long
    totalRows = tbl.Rows.Count

    If totalRows > 1 Then
        Dim startPage As Long, endPage As Long
        startPage = tbl.Rows(1).Range.Information(wdActiveEndPageNumber)
        endPage = tbl.Rows(totalRows).Range.Information(wdActiveEndPageNumber)

        ' Hanya repaginasi dan scan baris jika tabel benar-benar melintasi halaman!
        If startPage <> endPage Then
            ActiveDocument.Repaginate
            Dim r As Long
            For r = 1 To totalRows - 1
                If tbl.Rows(r).Range.Information(wdActiveEndPageNumber) <> _
                   tbl.Rows(r + 1).Range.Information(wdActiveEndPageNumber) Then
                    tbl.Rows(r).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
                End If
            Next r
        End If
    End If

    ' 6. Border bawah pada baris terakhir tabel
    tbl.Rows(totalRows).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle

CleanUpTable:
    On Error Resume Next
    If ownUndo And undoRec.IsRecordingCustomRecord Then
        undoRec.EndCustomRecord
    End If
    Options.Pagination = origPagination
    Application.ScreenUpdating = origScreenUpdating
End Sub

' ==============================================================================
' 2. FORMAT TABEL AKADEMIK APA 7TH EDITION
'    (3 Garis Horizontal: Atas, Bawah Header, dan Bawah Tabel. Tanpa Garis Vertikal)
' ==============================================================================
Sub FormatTabelAPA()
    If Not Selection.Information(wdWithInTable) Then
        If Not isSilentExecution Then
            MsgBox "Kursor harus berada di dalam tabel!", vbExclamation, "Format Tabel APA"
        End If
        Exit Sub
    End If

    CatatMacroTerakhir "FormatTabelAPA"

    Dim tbl As Table
    Set tbl = Selection.Tables(1)

    Application.ScreenUpdating = False

    On Error Resume Next
    tbl.Rows.Alignment = wdAlignRowCenter
    tbl.Rows.AllowBreakAcrossPages = False

    ' Clear all borders & shading, set 1.5 Line Spacing via Range directly
    tbl.Borders.Enable = False
    tbl.TopPadding = CentimetersToPoints(0.12)
    tbl.BottomPadding = CentimetersToPoints(0.12)
    tbl.LeftPadding = CentimetersToPoints(0.18)
    tbl.RightPadding = CentimetersToPoints(0.18)
    
    With tbl.Range
        .Shading.BackgroundPatternColor = wdColorAutomatic
        .Cells.VerticalAlignment = wdCellAlignVerticalCenter
        .ParagraphFormat.LineSpacingRule = wdLineSpace1pt5
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
    End With

    ' Header Row: Top line & Bottom line, Bold, 1.5 Line Spacing
    With tbl.Rows(1)
        .HeadingFormat = True
        .Range.Font.Bold = True
        .Range.ParagraphFormat.LineSpacingRule = wdLineSpace1pt5
        .Range.ParagraphFormat.SpaceBefore = 0
        .Range.ParagraphFormat.SpaceAfter = 0
        .Borders(wdBorderTop).LineStyle = wdLineStyleSingle
        .Borders(wdBorderTop).LineWidth = wdLineWidth100pt
        .Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
        .Borders(wdBorderBottom).LineWidth = wdLineWidth050pt
    End With

    ' Last Row: Bottom line
    With tbl.Rows(tbl.Rows.Count)
        .Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
        .Borders(wdBorderBottom).LineWidth = wdLineWidth100pt
    End With

    tbl.AutoFitBehavior wdAutoFitContent
    On Error GoTo 0

    Application.ScreenUpdating = True
End Sub

' ==============================================================================
' 3. UTILITY TABEL LAINNYA
' ==============================================================================
Sub KunciBarisTabel()
    ' Mencegah baris tabel terpotong di tengah halaman (AllowBreakAcrossPages = False)
    ' dan mengulang baris judul di halaman berikutnya (HeadingFormat = True)
    If Not Selection.Information(wdWithInTable) Then
        If Not isSilentExecution Then
            MsgBox "Kursor harus berada di dalam tabel!", vbExclamation, "Kunci Baris"
        End If
        Exit Sub
    End If

    CatatMacroTerakhir "KunciBarisTabel"

    Dim tbl As Table
    Set tbl = Selection.Tables(1)
    
    On Error Resume Next
    tbl.Rows.AllowBreakAcrossPages = False
    tbl.Rows(1).HeadingFormat = True
    On Error GoTo 0
    
    If Not isRepeatExecution And Not isSilentExecution Then
        MsgBox "Baris tabel berhasil dikunci agar tidak terpotong halaman dan judul akan berulang otomatis jika bersambung.", vbInformation, "Tabel Dikunci"
    End If
End Sub

Sub AutoFitTabelLebarHalaman()
    If Not Selection.Information(wdWithInTable) Then
        If Not isSilentExecution Then
            MsgBox "Kursor harus berada di dalam tabel!", vbExclamation, "AutoFit Tabel"
        End If
        Exit Sub
    End If

    CatatMacroTerakhir "AutoFitTabelLebarHalaman"

    Dim tbl As Table
    Set tbl = Selection.Tables(1)
    tbl.AutoFitBehavior wdAutoFitWindow
End Sub

Sub TambahZebraShadingTabel()
    If Not Selection.Information(wdWithInTable) Then
        If Not isSilentExecution Then
            MsgBox "Kursor harus berada di dalam tabel!", vbExclamation, "Zebra Shading"
        End If
        Exit Sub
    End If

    CatatMacroTerakhir "TambahZebraShadingTabel"

    Dim tbl As Table
    Dim r As Long
    Set tbl = Selection.Tables(1)

    Application.ScreenUpdating = False
    On Error Resume Next
    For r = 2 To tbl.Rows.Count
        If r Mod 2 = 1 Then
            tbl.Rows(r).Shading.BackgroundPatternColor = RGB(245, 245, 247)
        Else
            tbl.Rows(r).Shading.BackgroundPatternColor = wdColorAutomatic
        End If
    Next r
    On Error GoTo 0
    Application.ScreenUpdating = True
End Sub

Sub SetSpasiTabel15()
    ' Mengubah seluruh teks dalam tabel aktif menjadi spasi 1.5 baris (0pt space before/after)
    If Not Selection.Information(wdWithInTable) Then
        If Not isSilentExecution Then
            MsgBox "Kursor harus berada di dalam tabel!", vbExclamation, "Spasi Tabel 1.5"
        End If
        Exit Sub
    End If

    CatatMacroTerakhir "SetSpasiTabel15"

    Dim tbl As Table
    Set tbl = Selection.Tables(1)

    Application.ScreenUpdating = False
    With tbl.Range.ParagraphFormat
        .LineSpacingRule = wdLineSpace1pt5
        .SpaceBefore = 0
        .SpaceAfter = 0
    End With
    Application.ScreenUpdating = True

    If Not isRepeatExecution And Not isSilentExecution Then
        StatusBar = "Spasi baris tabel berhasil diubah menjadi 1.5 baris."
    End If
End Sub

Sub SetSpasiTabel10()
    ' Mengubah seluruh teks dalam tabel aktif menjadi spasi 1.0 (single)
    If Not Selection.Information(wdWithInTable) Then
        If Not isSilentExecution Then
            MsgBox "Kursor harus berada di dalam tabel!", vbExclamation, "Spasi Tabel 1.0"
        End If
        Exit Sub
    End If

    CatatMacroTerakhir "SetSpasiTabel10"

    Dim tbl As Table
    Set tbl = Selection.Tables(1)

    Application.ScreenUpdating = False
    With tbl.Range.ParagraphFormat
        .LineSpacingRule = wdLineSpaceSingle
        .SpaceBefore = 0
        .SpaceAfter = 0
    End With
    Application.ScreenUpdating = True

    If Not isRepeatExecution And Not isSilentExecution Then
        StatusBar = "Spasi baris tabel berhasil diubah menjadi 1.0 baris."
    End If
End Sub

' ==============================================================================
' 4. GANTI WARNA HEADER TABEL & SISTEM PRESET STYLE TABEL (COPY / APPLY / RESET)
' ==============================================================================
Sub UbahWarnaHeaderTabel()
    If Not Selection.Information(wdWithInTable) Then
        If Not isSilentExecution Then
            MsgBox "Kursor harus berada di dalam tabel!", vbExclamation, "Warna Header Tabel"
        End If
        Exit Sub
    End If

    Dim savedHeaderHex As String
    Dim savedHeaderFgHex As String
    savedHeaderHex = GetSetting("ErzyshVBA", "TableFormat", "HeaderColor", "E0C679")
    savedHeaderFgHex = GetSetting("ErzyshVBA", "TableFormat", "HeaderFontColor", "000000")

    Dim bgColor As Long
    Dim fgColor As Long
    Dim newBgHex As String
    Dim newFgHex As String

    If isRepeatExecution Then
        bgColor = HexToLongColor(savedHeaderHex, RGB(224, 198, 121))
        If UCase$(Trim$(savedHeaderFgHex)) = "AUTO" Then
            fgColor = wdColorAutomatic
        Else
            fgColor = HexToLongColor(savedHeaderFgHex, RGB(0, 0, 0))
        End If
        newBgHex = savedHeaderHex
        newFgHex = savedHeaderFgHex
    Else
        Dim pilihan As String
        pilihan = InputBox( _
            "=== GANTI WARNA HEADER TABEL ===" & vbCrLf & _
            "Warna aktif saat ini: #" & savedHeaderHex & vbCrLf & vbCrLf & _
            "Pilih preset warna atau ketik kode HEX (#RRGGBB):" & vbCrLf & _
            "0 = Reset ke Default BJ 41 Emas (#E0C679)" & vbCrLf & _
            "1 = Biru Navy (#1F4E79)" & vbCrLf & _
            "2 = Biru Muda Akademik (#D9E2F3)" & vbCrLf & _
            "3 = Abu-abu Profesional (#D9D9D9)" & vbCrLf & _
            "4 = Hijau Teknik (#2E7D32)" & vbCrLf & _
            "5 = Merah Marun (#8B1E3F)" & vbCrLf & _
            "6 = Polos / Tanpa Warna (Auto)" & vbCrLf & vbCrLf & _
            "Masukkan angka (0-6) atau kode HEX:", "Warna Header Tabel", "0")
        If StrPtr(pilihan) = 0 Then Exit Sub
        pilihan = UCase$(Trim$(pilihan))

        Select Case pilihan
            Case "0", ""
                newBgHex = "E0C679"
                newFgHex = "000000"
                bgColor = RGB(224, 198, 121)
                fgColor = RGB(0, 0, 0)
            Case "1"
                newBgHex = "1F4E79"
                newFgHex = "FFFFFF"
                bgColor = RGB(31, 78, 121)
                fgColor = RGB(255, 255, 255)
            Case "2"
                newBgHex = "D9E2F3"
                newFgHex = "000000"
                bgColor = RGB(217, 226, 243)
                fgColor = RGB(0, 0, 0)
            Case "3"
                newBgHex = "D9D9D9"
                newFgHex = "000000"
                bgColor = RGB(217, 217, 217)
                fgColor = RGB(0, 0, 0)
            Case "4"
                newBgHex = "2E7D32"
                newFgHex = "FFFFFF"
                bgColor = RGB(46, 125, 50)
                fgColor = RGB(255, 255, 255)
            Case "5"
                newBgHex = "8B1E3F"
                newFgHex = "FFFFFF"
                bgColor = RGB(139, 30, 63)
                fgColor = RGB(255, 255, 255)
            Case "6"
                newBgHex = "AUTO"
                newFgHex = "000000"
                bgColor = wdColorAutomatic
                fgColor = RGB(0, 0, 0)
            Case Else
                Dim parsedClr As Long
                parsedClr = HexToLongColor(pilihan, -999999)
                If parsedClr = -999999 Then
                    If Not isSilentExecution Then
                        MsgBox "Kode warna tidak valid! Gunakan angka 0-6 atau format HEX 6 digit (contoh: #1F4E79).", vbExclamation, "Warna Header Tabel"
                    End If
                    Exit Sub
                End If
                bgColor = parsedClr
                fgColor = GetContrastTextColor(bgColor)
                newBgHex = LongColorToHex(bgColor)
                newFgHex = LongColorToHex(fgColor)
        End Select

        SaveSetting "ErzyshVBA", "TableFormat", "HeaderColor", newBgHex
        SaveSetting "ErzyshVBA", "TableFormat", "HeaderFontColor", newFgHex
    End If

    CatatMacroTerakhir "UbahWarnaHeaderTabel"

    Dim tbl As Table
    Set tbl = Selection.Tables(1)

    Dim undoRec As UndoRecord
    Dim ownUndo As Boolean
    Set undoRec = Application.UndoRecord
    ownUndo = Not undoRec.IsRecordingCustomRecord
    If ownUndo Then
        undoRec.StartCustomRecord "Ubah Warna Header Tabel"
    End If

    Application.ScreenUpdating = False
    On Error Resume Next
    With tbl.Rows(1).Range
        .Shading.BackgroundPatternColor = bgColor
        .Font.Color = fgColor
    End With
    On Error GoTo 0
    Application.ScreenUpdating = True

    If ownUndo And undoRec.IsRecordingCustomRecord Then
        undoRec.EndCustomRecord
    End If
End Sub

Sub SimpanPresetTabel()
    If Not Selection.Information(wdWithInTable) Then
        If Not isSilentExecution Then
            MsgBox "Kursor harus berada di dalam tabel yang style-nya ingin disalin/disimpan!", vbExclamation, "Simpan Preset Tabel"
        End If
        Exit Sub
    End If

    Dim slotList As String
    Dim sIdx As Long
    Dim sName As String
    slotList = ""
    For sIdx = 1 To 5
        sName = GetSetting("ErzyshVBA", "TablePreset" & CStr(sIdx), "Name", "")
        If Len(Trim$(sName)) = 0 Then sName = "(Kosong)"
        slotList = slotList & CStr(sIdx) & " = " & sName & vbCrLf
    Next sIdx

    Dim slotChoice As String
    slotChoice = InputBox( _
        "=== SIMPAN / COPY STYLE TABEL SAAT INI ===" & vbCrLf & _
        "Pilih slot preset (1 - 5) untuk menyimpan style tabel ini:" & vbCrLf & vbCrLf & _
        slotList & vbCrLf & _
        "Masukkan angka slot (1 - 5):", "Simpan Preset Tabel", "1")
    If StrPtr(slotChoice) = 0 Then Exit Sub
    slotChoice = Trim$(slotChoice)

    If slotChoice <> "1" And slotChoice <> "2" And slotChoice <> "3" And slotChoice <> "4" And slotChoice <> "5" Then
        MsgBox "Slot tidak valid! Pilih angka 1 sampai 5.", vbExclamation, "Simpan Preset Tabel"
        Exit Sub
    End If

    Dim defaultName As String
    defaultName = GetSetting("ErzyshVBA", "TablePreset" & slotChoice, "Name", "")
    If Len(Trim$(defaultName)) = 0 Then defaultName = "Style Tabel " & slotChoice

    Dim presetName As String
    presetName = InputBox("Beri nama untuk Preset Slot " & slotChoice & ":", "Nama Preset Tabel", defaultName)
    If StrPtr(presetName) = 0 Then Exit Sub
    presetName = Trim$(presetName)
    If Len(presetName) = 0 Then presetName = defaultName

    Dim tbl As Table
    Set tbl = Selection.Tables(1)

    Dim hdrCellRng As Range
    Dim bodyCellRng As Range
    Set hdrCellRng = tbl.Rows(1).Cells(1).Range
    If tbl.Rows.Count >= 2 Then
        Set bodyCellRng = tbl.Rows(2).Cells(1).Range
    Else
        Set bodyCellRng = tbl.Rows(1).Cells(1).Range
    End If

    On Error Resume Next
    Dim hdrBg As Long, hdrParaBg As Long
    hdrBg = hdrCellRng.Shading.BackgroundPatternColor
    If hdrBg = wdUndefined Then hdrBg = tbl.Rows(1).Shading.BackgroundPatternColor
    hdrParaBg = hdrCellRng.Paragraphs(1).Shading.BackgroundPatternColor

    Dim hdrFg As Long
    hdrFg = hdrCellRng.Font.Color

    Dim hdrBold As Long
    hdrBold = hdrCellRng.Font.Bold
    If hdrBold = wdUndefined Then hdrBold = True

    Dim hdrFontName As String
    hdrFontName = SafeFontName(hdrCellRng, "Times New Roman")
    Dim hdrFontSize As Single
    hdrFontSize = SafeFontSize(hdrCellRng, 11)
    Dim hdrAlign As Long
    hdrAlign = SafeAlign(hdrCellRng, wdAlignParagraphCenter)

    Dim bodyFontName As String
    bodyFontName = SafeFontName(bodyCellRng, "Times New Roman")
    Dim bodyFontSize As Single
    bodyFontSize = SafeFontSize(bodyCellRng, 11)
    Dim bodyBg As Long, bodyParaBg As Long
    bodyBg = bodyCellRng.Shading.BackgroundPatternColor
    bodyParaBg = bodyCellRng.Paragraphs(1).Shading.BackgroundPatternColor
    Dim bodyFg As Long
    bodyFg = bodyCellRng.Font.Color
    Dim bodyAlign As Long
    bodyAlign = SafeAlign(bodyCellRng, wdAlignParagraphLeft)

    Dim lsRule As Long
    lsRule = bodyCellRng.ParagraphFormat.LineSpacingRule
    If lsRule < 0 Or lsRule > 5 Then lsRule = wdLineSpace1pt5
    Dim lsVal As Single
    lsVal = bodyCellRng.ParagraphFormat.LineSpacing
    If lsVal <= 0 Or lsVal > 1000 Then lsVal = 18

    Dim lastRowIdx As Long, lastColIdx As Long
    lastRowIdx = tbl.Rows.Count
    lastColIdx = tbl.Rows(1).Cells.Count

    Dim bTop As Long, bHdrBot As Long, bBot As Long, bLeft As Long, bRight As Long, bInH As Long, bInV As Long
    Dim bTopW As Long, bHdrBotW As Long, bBotW As Long, bLeftW As Long, bRightW As Long, bInHW As Long, bInVW As Long
    Dim bClrHex As String

    bTop = SafeBorderStyle(tbl.Borders(wdBorderTop), tbl.Rows(1).Cells(1).Borders(wdBorderTop), wdLineStyleSingle)
    bHdrBot = SafeBorderStyle(tbl.Rows(1).Borders(wdBorderBottom), tbl.Rows(1).Cells(1).Borders(wdBorderBottom), wdLineStyleSingle)
    bBot = SafeBorderStyle(tbl.Borders(wdBorderBottom), tbl.Rows(lastRowIdx).Cells(1).Borders(wdBorderBottom), wdLineStyleSingle)
    bLeft = SafeBorderStyle(tbl.Borders(wdBorderLeft), tbl.Rows(1).Cells(1).Borders(wdBorderLeft), wdLineStyleNone)
    bRight = SafeBorderStyle(tbl.Borders(wdBorderRight), tbl.Rows(1).Cells(lastColIdx).Borders(wdBorderRight), wdLineStyleNone)
    bInH = SafeBorderStyle(tbl.Borders(wdBorderHorizontal), bodyCellRng.Borders(wdBorderTop), wdLineStyleNone)
    bInV = SafeBorderStyle(tbl.Borders(wdBorderVertical), bodyCellRng.Borders(wdBorderLeft), wdLineStyleNone)

    bTopW = SafeBorderWidth(tbl.Borders(wdBorderTop), tbl.Rows(1).Cells(1).Borders(wdBorderTop), wdLineWidth050pt)
    bHdrBotW = SafeBorderWidth(tbl.Rows(1).Borders(wdBorderBottom), tbl.Rows(1).Cells(1).Borders(wdBorderBottom), wdLineWidth050pt)
    bBotW = SafeBorderWidth(tbl.Borders(wdBorderBottom), tbl.Rows(lastRowIdx).Cells(1).Borders(wdBorderBottom), wdLineWidth050pt)
    bLeftW = SafeBorderWidth(tbl.Borders(wdBorderLeft), tbl.Rows(1).Cells(1).Borders(wdBorderLeft), wdLineWidth050pt)
    bRightW = SafeBorderWidth(tbl.Borders(wdBorderRight), tbl.Rows(1).Cells(lastColIdx).Borders(wdBorderRight), wdLineWidth050pt)
    bInHW = SafeBorderWidth(tbl.Borders(wdBorderHorizontal), bodyCellRng.Borders(wdBorderTop), wdLineWidth050pt)
    bInVW = SafeBorderWidth(tbl.Borders(wdBorderVertical), bodyCellRng.Borders(wdBorderLeft), wdLineWidth050pt)

    bClrHex = SafeBorderColor(tbl.Borders(wdBorderTop), tbl.Rows(1).Cells(1).Borders(wdBorderTop))

    Dim tblAlign As Long
    tblAlign = tbl.Rows.Alignment
    If tblAlign < 0 Or tblAlign > 2 Or tblAlign = wdUndefined Then tblAlign = wdAlignRowCenter

    Dim padTop As Single, padBot As Single, padLeft As Single, padRight As Single
    padTop = tbl.TopPadding
    padBot = tbl.BottomPadding
    padLeft = tbl.LeftPadding
    padRight = tbl.RightPadding
    If padTop < 0 Or padTop > 100 Then padTop = CentimetersToPoints(0.12)
    If padBot < 0 Or padBot > 100 Then padBot = CentimetersToPoints(0.12)
    If padLeft < 0 Or padLeft > 100 Then padLeft = CentimetersToPoints(0.18)
    If padRight < 0 Or padRight > 100 Then padRight = CentimetersToPoints(0.18)

    Dim zebraHex As String, zebraParaHex As String
    zebraHex = "AUTO"
    zebraParaHex = "AUTO"
    If tbl.Rows.Count >= 3 Then
        Dim r3Bg As Long, r3ParaBg As Long
        r3Bg = tbl.Rows(3).Cells(1).Shading.BackgroundPatternColor
        If r3Bg <> wdColorAutomatic And r3Bg <> wdUndefined And r3Bg <> bodyBg Then
            zebraHex = LongColorToHex(r3Bg)
        End If
        r3ParaBg = tbl.Rows(3).Cells(1).Range.Paragraphs(1).Shading.BackgroundPatternColor
        If r3ParaBg <> wdColorAutomatic And r3ParaBg <> wdUndefined And r3ParaBg <> bodyParaBg Then
            zebraParaHex = LongColorToHex(r3ParaBg)
        End If
    End If
    On Error GoTo 0

    Dim sectionName As String
    sectionName = "TablePreset" & slotChoice

    SaveSetting "ErzyshVBA", sectionName, "Name", presetName
    SaveSetting "ErzyshVBA", sectionName, "HeaderBg", LongColorToHex(hdrBg)
    SaveSetting "ErzyshVBA", sectionName, "HeaderParaBg", LongColorToHex(hdrParaBg)
    SaveSetting "ErzyshVBA", sectionName, "HeaderFg", LongColorToHex(hdrFg)
    SaveSetting "ErzyshVBA", sectionName, "HeaderBold", CStr(IIf(hdrBold <> 0, 1, 0))
    SaveSetting "ErzyshVBA", sectionName, "HeaderFontName", hdrFontName
    SaveSetting "ErzyshVBA", sectionName, "HeaderFontSize", CStr(hdrFontSize)
    SaveSetting "ErzyshVBA", sectionName, "HeaderAlign", CStr(hdrAlign)
    SaveSetting "ErzyshVBA", sectionName, "BodyFontName", bodyFontName
    SaveSetting "ErzyshVBA", sectionName, "BodyFontSize", CStr(bodyFontSize)
    SaveSetting "ErzyshVBA", sectionName, "BodyBg", LongColorToHex(bodyBg)
    SaveSetting "ErzyshVBA", sectionName, "BodyParaBg", LongColorToHex(bodyParaBg)
    SaveSetting "ErzyshVBA", sectionName, "BodyFg", LongColorToHex(bodyFg)
    SaveSetting "ErzyshVBA", sectionName, "BodyAlign", CStr(bodyAlign)
    SaveSetting "ErzyshVBA", sectionName, "LineSpacingRule", CStr(lsRule)
    SaveSetting "ErzyshVBA", sectionName, "LineSpacingVal", CStr(lsVal)
    SaveSetting "ErzyshVBA", sectionName, "BorderTop", CStr(bTop)
    SaveSetting "ErzyshVBA", sectionName, "BorderHeaderBottom", CStr(bHdrBot)
    SaveSetting "ErzyshVBA", sectionName, "BorderBottom", CStr(bBot)
    SaveSetting "ErzyshVBA", sectionName, "BorderLeft", CStr(bLeft)
    SaveSetting "ErzyshVBA", sectionName, "BorderRight", CStr(bRight)
    SaveSetting "ErzyshVBA", sectionName, "BorderInsideH", CStr(bInH)
    SaveSetting "ErzyshVBA", sectionName, "BorderInsideV", CStr(bInV)
    SaveSetting "ErzyshVBA", sectionName, "BorderTopWidth", CStr(bTopW)
    SaveSetting "ErzyshVBA", sectionName, "BorderHeaderBottomWidth", CStr(bHdrBotW)
    SaveSetting "ErzyshVBA", sectionName, "BorderBottomWidth", CStr(bBotW)
    SaveSetting "ErzyshVBA", sectionName, "BorderLeftWidth", CStr(bLeftW)
    SaveSetting "ErzyshVBA", sectionName, "BorderRightWidth", CStr(bRightW)
    SaveSetting "ErzyshVBA", sectionName, "BorderInsideHWidth", CStr(bInHW)
    SaveSetting "ErzyshVBA", sectionName, "BorderInsideVWidth", CStr(bInVW)
    SaveSetting "ErzyshVBA", sectionName, "BorderColor", bClrHex
    SaveSetting "ErzyshVBA", sectionName, "TableAlign", CStr(tblAlign)
    SaveSetting "ErzyshVBA", sectionName, "TopPadding", CStr(padTop)
    SaveSetting "ErzyshVBA", sectionName, "BottomPadding", CStr(padBot)
    SaveSetting "ErzyshVBA", sectionName, "LeftPadding", CStr(padLeft)
    SaveSetting "ErzyshVBA", sectionName, "RightPadding", CStr(padRight)
    SaveSetting "ErzyshVBA", sectionName, "ZebraBg", zebraHex
    SaveSetting "ErzyshVBA", sectionName, "ZebraParaBg", zebraParaHex

    SaveSetting "ErzyshVBA", "TableFormat", "ActivePreset", slotChoice
    ' Catat TerapkanPresetTabel agar Ctrl+Shift+R / Ctrl+Shift+B langsung menyalin style ke tabel lain
    CatatMacroTerakhir "TerapkanPresetTabel"

    If Not isSilentExecution Then
        MsgBox "Style tabel '" & presetName & "' berhasil disimpan ke Slot " & slotChoice & "!" & vbCrLf & _
               "Anda bisa langsung menekan Ctrl+Shift+R (atau Ctrl+Shift+B untuk batch) pada tabel lain untuk menerapkan style ini.", _
               vbInformation, "Preset Tersimpan"
    End If
End Sub

Sub TerapkanPresetTabel()
    If Not Selection.Information(wdWithInTable) Then
        If Not isSilentExecution Then
            MsgBox "Kursor harus berada di dalam tabel!", vbExclamation, "Terapkan Preset Tabel"
        End If
        Exit Sub
    End If

    Dim activeSlot As String
    activeSlot = GetSetting("ErzyshVBA", "TableFormat", "ActivePreset", "0")

    Dim chosenSlot As String
    If isRepeatExecution Then
        chosenSlot = activeSlot
    Else
        Dim menuTxt As String
        Dim sIdx As Long
        Dim sName As String
        menuTxt = "=== TERAPKAN PRESET / RESET STYLE TABEL ===" & vbCrLf & _
                  "0 = [Bawaan] Default BJ 41 Emas (Reset)" & vbCrLf
        For sIdx = 1 To 5
            sName = GetSetting("ErzyshVBA", "TablePreset" & CStr(sIdx), "Name", "")
            If Len(Trim$(sName)) = 0 Then sName = "(Kosong)"
            menuTxt = menuTxt & CStr(sIdx) & " = " & sName & vbCrLf
        Next sIdx

        chosenSlot = InputBox(menuTxt & vbCrLf & "Pilih preset (0 - 5):", "Terapkan Preset Tabel", activeSlot)
        If StrPtr(chosenSlot) = 0 Then Exit Sub
        chosenSlot = Trim$(chosenSlot)
        If Len(chosenSlot) = 0 Then chosenSlot = activeSlot
    End If

    If chosenSlot <> "0" And chosenSlot <> "1" And chosenSlot <> "2" And _
       chosenSlot <> "3" And chosenSlot <> "4" And chosenSlot <> "5" Then
        If Not isSilentExecution Then
            MsgBox "Pilihan preset tidak valid! Masukkan angka 0 sampai 5.", vbExclamation, "Terapkan Preset Tabel"
        End If
        Exit Sub
    End If

    SaveSetting "ErzyshVBA", "TableFormat", "ActivePreset", chosenSlot

    If chosenSlot = "0" Then
        SaveSetting "ErzyshVBA", "TableFormat", "HeaderColor", "E0C679"
        SaveSetting "ErzyshVBA", "TableFormat", "HeaderFontColor", "000000"
        Dim prevRep As Boolean
        prevRep = isRepeatExecution
        isRepeatExecution = True
        FormatTabelTeknik
        isRepeatExecution = prevRep
        CatatMacroTerakhir "TerapkanPresetTabel"
        Exit Sub
    End If

    Dim sectionName As String
    sectionName = "TablePreset" & chosenSlot
    Dim presetName As String
    presetName = GetSetting("ErzyshVBA", sectionName, "Name", "")
    If Len(Trim$(presetName)) = 0 Then
        If Not isSilentExecution Then
            MsgBox "Slot " & chosenSlot & " masih kosong! Simpan style tabel terlebih dahulu lewat 'Simpan / Copy Style Tabel'.", vbExclamation, "Preset Kosong"
        End If
        Exit Sub
    End If

    CatatMacroTerakhir "TerapkanPresetTabel"

    Dim hdrBgHex As String, hdrParaBgHex As String, hdrFgHex As String, hdrFontName As String
    Dim hdrBold As Boolean, hdrFontSize As Single, hdrAlign As Long
    Dim bodyFontName As String, bodyFontSize As Single, bodyBgHex As String, bodyParaBgHex As String, bodyFgHex As String, bodyAlign As Long
    Dim lsRule As Long, lsVal As Single
    Dim bTop As Long, bHdrBot As Long, bBot As Long, bLeft As Long, bRight As Long, bInH As Long, bInV As Long
    Dim bTopW As Long, bHdrBotW As Long, bBotW As Long, bLeftW As Long, bRightW As Long, bInHW As Long, bInVW As Long
    Dim bClrHex As String
    Dim tblAlign As Long, padTop As Single, padBot As Single, padLeft As Single, padRight As Single
    Dim zebraHex As String, zebraParaHex As String

    hdrBgHex = GetSetting("ErzyshVBA", sectionName, "HeaderBg", "E0C679")
    hdrParaBgHex = GetSetting("ErzyshVBA", sectionName, "HeaderParaBg", "AUTO")
    hdrFgHex = GetSetting("ErzyshVBA", sectionName, "HeaderFg", "000000")
    hdrBold = (GetSetting("ErzyshVBA", sectionName, "HeaderBold", "1") = "1")
    hdrFontName = GetSetting("ErzyshVBA", sectionName, "HeaderFontName", "Times New Roman")
    hdrFontSize = CSng(Val(GetSetting("ErzyshVBA", sectionName, "HeaderFontSize", "11")))
    hdrAlign = CLng(Val(GetSetting("ErzyshVBA", sectionName, "HeaderAlign", CStr(wdAlignParagraphCenter))))

    bodyFontName = GetSetting("ErzyshVBA", sectionName, "BodyFontName", "Times New Roman")
    bodyFontSize = CSng(Val(GetSetting("ErzyshVBA", sectionName, "BodyFontSize", "11")))
    bodyBgHex = GetSetting("ErzyshVBA", sectionName, "BodyBg", "AUTO")
    bodyParaBgHex = GetSetting("ErzyshVBA", sectionName, "BodyParaBg", "AUTO")
    bodyFgHex = GetSetting("ErzyshVBA", sectionName, "BodyFg", "AUTO")
    bodyAlign = CLng(Val(GetSetting("ErzyshVBA", sectionName, "BodyAlign", CStr(wdAlignParagraphLeft))))
    lsRule = CLng(Val(GetSetting("ErzyshVBA", sectionName, "LineSpacingRule", CStr(wdLineSpace1pt5))))
    lsVal = CSng(Val(GetSetting("ErzyshVBA", sectionName, "LineSpacingVal", "18")))

    bTop = CLng(Val(GetSetting("ErzyshVBA", sectionName, "BorderTop", CStr(wdLineStyleSingle))))
    bHdrBot = CLng(Val(GetSetting("ErzyshVBA", sectionName, "BorderHeaderBottom", CStr(wdLineStyleSingle))))
    bBot = CLng(Val(GetSetting("ErzyshVBA", sectionName, "BorderBottom", CStr(wdLineStyleSingle))))
    bLeft = CLng(Val(GetSetting("ErzyshVBA", sectionName, "BorderLeft", CStr(wdLineStyleNone))))
    bRight = CLng(Val(GetSetting("ErzyshVBA", sectionName, "BorderRight", CStr(wdLineStyleNone))))
    bInH = CLng(Val(GetSetting("ErzyshVBA", sectionName, "BorderInsideH", CStr(wdLineStyleNone))))
    bInV = CLng(Val(GetSetting("ErzyshVBA", sectionName, "BorderInsideV", CStr(wdLineStyleNone))))

    bTopW = CLng(Val(GetSetting("ErzyshVBA", sectionName, "BorderTopWidth", CStr(wdLineWidth050pt))))
    bHdrBotW = CLng(Val(GetSetting("ErzyshVBA", sectionName, "BorderHeaderBottomWidth", CStr(wdLineWidth050pt))))
    bBotW = CLng(Val(GetSetting("ErzyshVBA", sectionName, "BorderBottomWidth", CStr(wdLineWidth050pt))))
    bLeftW = CLng(Val(GetSetting("ErzyshVBA", sectionName, "BorderLeftWidth", CStr(wdLineWidth050pt))))
    bRightW = CLng(Val(GetSetting("ErzyshVBA", sectionName, "BorderRightWidth", CStr(wdLineWidth050pt))))
    bInHW = CLng(Val(GetSetting("ErzyshVBA", sectionName, "BorderInsideHWidth", CStr(wdLineWidth050pt))))
    bInVW = CLng(Val(GetSetting("ErzyshVBA", sectionName, "BorderInsideVWidth", CStr(wdLineWidth050pt))))

    bClrHex = GetSetting("ErzyshVBA", sectionName, "BorderColor", "000000")
    tblAlign = CLng(Val(GetSetting("ErzyshVBA", sectionName, "TableAlign", CStr(wdAlignRowCenter))))
    padTop = CSng(Val(GetSetting("ErzyshVBA", sectionName, "TopPadding", CStr(CentimetersToPoints(0.12)))))
    padBot = CSng(Val(GetSetting("ErzyshVBA", sectionName, "BottomPadding", CStr(CentimetersToPoints(0.12)))))
    padLeft = CSng(Val(GetSetting("ErzyshVBA", sectionName, "LeftPadding", CStr(CentimetersToPoints(0.18)))))
    padRight = CSng(Val(GetSetting("ErzyshVBA", sectionName, "RightPadding", CStr(CentimetersToPoints(0.18)))))

    zebraHex = GetSetting("ErzyshVBA", sectionName, "ZebraBg", "AUTO")
    zebraParaHex = GetSetting("ErzyshVBA", sectionName, "ZebraParaBg", "AUTO")

    Dim tbl As Table
    Set tbl = Selection.Tables(1)

    Dim undoRec As UndoRecord
    Dim ownUndo As Boolean
    Set undoRec = Application.UndoRecord
    ownUndo = Not undoRec.IsRecordingCustomRecord
    If ownUndo Then
        undoRec.StartCustomRecord "Terapkan Preset Tabel: " & presetName
    End If

    Application.ScreenUpdating = False
    On Error Resume Next

    tbl.Rows.Alignment = tblAlign
    tbl.Rows.AllowBreakAcrossPages = False
    tbl.TopPadding = padTop
    tbl.BottomPadding = padBot
    tbl.LeftPadding = padLeft
    tbl.RightPadding = padRight

    tbl.Borders.Enable = False
    With tbl.Range
        .Shading.BackgroundPatternColor = HexToLongColor(bodyBgHex, wdColorAutomatic)
        .ParagraphFormat.Shading.BackgroundPatternColor = HexToLongColor(bodyParaBgHex, wdColorAutomatic)
        .Font.Name = bodyFontName
        .Font.Size = bodyFontSize
        If UCase$(bodyFgHex) = "AUTO" Then
            .Font.Color = wdColorAutomatic
        Else
            .Font.Color = HexToLongColor(bodyFgHex, wdColorAutomatic)
        End If
        .Cells.VerticalAlignment = wdCellAlignVerticalCenter
        .ParagraphFormat.Alignment = bodyAlign
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
        .ParagraphFormat.LineSpacingRule = lsRule
        If lsRule = wdLineSpaceMultiple Or lsRule = wdLineSpaceExactly Or lsRule = wdLineSpaceAtLeast Then
            .ParagraphFormat.LineSpacing = lsVal
        End If
    End With

    ' Apply ALL 6 Borders safely
    Dim bClr As Long
    bClr = HexToLongColor(bClrHex, RGB(0, 0, 0))
    ApplyBorderSafe tbl.Borders(wdBorderTop), bTop, bTopW, bClr
    ApplyBorderSafe tbl.Borders(wdBorderBottom), bBot, bBotW, bClr
    ApplyBorderSafe tbl.Borders(wdBorderLeft), bLeft, bLeftW, bClr
    ApplyBorderSafe tbl.Borders(wdBorderRight), bRight, bRightW, bClr
    ApplyBorderSafe tbl.Borders(wdBorderHorizontal), bInH, bInHW, bClr
    ApplyBorderSafe tbl.Borders(wdBorderVertical), bInV, bInVW, bClr

    ' Apply Zebra cell & paragraph shading if saved
    If (UCase$(zebraHex) <> "AUTO" Or UCase$(zebraParaHex) <> "AUTO") And tbl.Rows.Count >= 2 Then
        Dim zebraClr As Long, zebraParaClr As Long
        Dim rIdx As Long
        zebraClr = HexToLongColor(zebraHex, wdColorAutomatic)
        zebraParaClr = HexToLongColor(zebraParaHex, wdColorAutomatic)
        For rIdx = 2 To tbl.Rows.Count
            If rIdx Mod 2 = 1 Then
                If UCase$(zebraHex) <> "AUTO" Then
                    tbl.Rows(rIdx).Shading.BackgroundPatternColor = zebraClr
                End If
                If UCase$(zebraParaHex) <> "AUTO" Then
                    tbl.Rows(rIdx).Range.ParagraphFormat.Shading.BackgroundPatternColor = zebraParaClr
                End If
            End If
        Next rIdx
    End If

    ' Apply Header Row (Row 1)
    With tbl.Rows(1)
        .HeadingFormat = True
        .Range.Shading.BackgroundPatternColor = HexToLongColor(hdrBgHex, RGB(224, 198, 121))
        .Range.ParagraphFormat.Shading.BackgroundPatternColor = HexToLongColor(hdrParaBgHex, wdColorAutomatic)
        If UCase$(hdrFgHex) = "AUTO" Then
            .Range.Font.Color = wdColorAutomatic
        Else
            .Range.Font.Color = HexToLongColor(hdrFgHex, RGB(0, 0, 0))
        End If
        .Range.Font.Bold = hdrBold
        .Range.Font.Name = hdrFontName
        .Range.Font.Size = hdrFontSize
        .Range.ParagraphFormat.Alignment = hdrAlign
        ApplyBorderSafe .Borders(wdBorderBottom), bHdrBot, bHdrBotW, bClr
    End With

    On Error GoTo 0
    Application.ScreenUpdating = True

    If ownUndo And undoRec.IsRecordingCustomRecord Then
        undoRec.EndCustomRecord
    End If
End Sub

' ==============================================================================
' 5. COLOR & SAFE PROPERTY HELPERS
' ==============================================================================
Private Function HexToLongColor(ByVal hexStr As String, ByVal fallbackColor As Long) As Long
    Dim clean As String
    clean = UCase$(Replace(Trim$(hexStr), "#", ""))
    If clean = "AUTO" Then
        HexToLongColor = wdColorAutomatic
        Exit Function
    End If
    If Len(clean) <> 6 Then
        HexToLongColor = fallbackColor
        Exit Function
    End If

    Dim i As Long, ch As String
    For i = 1 To 6
        ch = Mid$(clean, i, 1)
        If InStr("0123456789ABCDEF", ch) = 0 Then
            HexToLongColor = fallbackColor
            Exit Function
        End If
    Next i

    Dim r As Long, g As Long, b As Long
    r = Val("&H" & Mid$(clean, 1, 2))
    g = Val("&H" & Mid$(clean, 3, 2))
    b = Val("&H" & Mid$(clean, 5, 2))
    HexToLongColor = RGB(r, g, b)
End Function

Private Function LongColorToHex(ByVal clr As Long) As String
    If clr = wdColorAutomatic Or clr = wdUndefined Or clr < 0 Then
        LongColorToHex = "AUTO"
        Exit Function
    End If
    Dim r As Long, g As Long, b As Long
    r = clr And &HFF&
    g = (clr \ &H100&) And &HFF&
    b = (clr \ &H10000) And &HFF&
    LongColorToHex = Right$("0" & Hex$(r), 2) & Right$("0" & Hex$(g), 2) & Right$("0" & Hex$(b), 2)
End Function

Private Function GetContrastTextColor(ByVal bgColor As Long) As Long
    If bgColor = wdColorAutomatic Or bgColor < 0 Then
        GetContrastTextColor = RGB(0, 0, 0)
        Exit Function
    End If
    Dim r As Long, g As Long, b As Long
    Dim lum As Double
    r = bgColor And &HFF&
    g = (bgColor \ &H100&) And &HFF&
    b = (bgColor \ &H10000) And &HFF&
    lum = 0.299 * r + 0.587 * g + 0.114 * b
    If lum < 140 Then
        GetContrastTextColor = RGB(255, 255, 255)
    Else
        GetContrastTextColor = RGB(0, 0, 0)
    End If
End Function

Private Function SafeFontName(ByVal rng As Range, ByVal fallback As String) As String
    On Error Resume Next
    Dim fName As String
    fName = Trim$(rng.Font.Name)
    If Len(fName) = 0 Then
        SafeFontName = fallback
    Else
        SafeFontName = fName
    End If
    On Error GoTo 0
End Function

Private Function SafeFontSize(ByVal rng As Range, ByVal fallback As Single) As Single
    On Error Resume Next
    Dim fSize As Single
    fSize = rng.Font.Size
    If fSize <= 0 Or fSize >= 1638 Or fSize = wdUndefined Then
        SafeFontSize = fallback
    Else
        SafeFontSize = fSize
    End If
    On Error GoTo 0
End Function

Private Function SafeAlign(ByVal rng As Range, ByVal fallback As Long) As Long
    On Error Resume Next
    Dim al As Long
    al = rng.ParagraphFormat.Alignment
    If al < 0 Or al > 9 Or al = wdUndefined Then
        SafeAlign = fallback
    Else
        SafeAlign = al
    End If
    On Error GoTo 0
End Function

Private Function SafeBorderStyle(ByVal tblBrd As Border, ByVal cellBrd As Border, ByVal fallback As Long) As Long
    On Error Resume Next
    Dim st As Long
    st = tblBrd.LineStyle
    If st = wdUndefined Or st < 0 Or st > 24 Then
        st = cellBrd.LineStyle
    End If
    If st = wdUndefined Or st < 0 Or st > 24 Then
        SafeBorderStyle = fallback
    Else
        SafeBorderStyle = st
    End If
    On Error GoTo 0
End Function

Private Function SafeBorderWidth(ByVal tblBrd As Border, ByVal cellBrd As Border, ByVal fallback As Long) As Long
    On Error Resume Next
    Dim w As Long
    w = tblBrd.LineWidth
    If w = wdUndefined Or w <= 0 Then
        w = cellBrd.LineWidth
    End If
    If w = wdUndefined Or w <= 0 Then
        SafeBorderWidth = fallback
    Else
        SafeBorderWidth = w
    End If
    On Error GoTo 0
End Function

Private Function SafeBorderColor(ByVal tblBrd As Border, ByVal cellBrd As Border) As String
    On Error Resume Next
    Dim clr As Long
    clr = tblBrd.Color
    If clr = wdUndefined Or clr = wdColorAutomatic Or clr < 0 Then
        clr = cellBrd.Color
    End If
    SafeBorderColor = LongColorToHex(clr)
    On Error GoTo 0
End Function

Private Sub ApplyBorderSafe(ByVal brd As Border, ByVal lineStyle As Long, ByVal lineWidth As Long, ByVal clr As Long)
    On Error Resume Next
    brd.LineStyle = lineStyle
    If lineStyle <> wdLineStyleNone Then
        If lineWidth > 0 And lineWidth <> wdUndefined Then
            brd.LineWidth = lineWidth
        End If
        If clr <> wdColorAutomatic And clr <> wdUndefined Then
            brd.Color = clr
        End If
    End If
    On Error GoTo 0
End Sub
