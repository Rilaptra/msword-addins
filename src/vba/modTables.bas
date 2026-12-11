Attribute VB_Name = "modTables"
Option Explicit

' ==============================================================================
'  ERZYSH TABLE ENGINEERING & FORMATTING SUITE
'  Provides BJ 41 Technical table styling, APA 7th academic formatting,
'  anti-split row protection, and O(P log N) page-break border intelligence.
' ==============================================================================

' ==============================================================================
' 1. FORMAT TABEL TEKNIK (BJ 41)
' ==============================================================================
Sub FormatTabelTeknik()
    Dim tbl As Table
    Set tbl = GetActiveTable("Peringatan Format Tabel")
    If tbl Is Nothing Then Exit Sub

    ' Retrieve previously saved preferences (cached)
    Dim savedFontSize As String
    Dim savedAlign As String
    Dim savedLineSpacing As String
    savedFontSize = GetSettingCached("TableFormat", "FontSize", "11")
    savedAlign = GetSettingCached("TableFormat", "Alignment", "C")
    savedLineSpacing = GetSettingCached("TableFormat", "LineSpacing", "1.5")

    Dim tableFontSize As Single
    Dim alignKey As String
    Dim lineSpacingKey As String

    If isRepeatExecution Then
        If IsNumeric(savedFontSize) Then
            tableFontSize = CSng(savedFontSize)
        Else
            tableFontSize = 11
        End If
        If tableFontSize <= 0 Or tableFontSize > 100 Then tableFontSize = 11
        alignKey = savedAlign
        lineSpacingKey = savedLineSpacing
    Else
        Dim inputSize As String
        inputSize = InputBox("Ukuran Font Tabel (Enter untuk default " & savedFontSize & " pt):", "Ukuran Font", savedFontSize)
        If StrPtr(inputSize) = 0 Then Exit Sub
        If Len(Trim$(inputSize)) = 0 Or Not IsNumeric(inputSize) Then
            inputSize = savedFontSize
        End If
        tableFontSize = CSng(inputSize)
        If tableFontSize <= 0 Or tableFontSize > 100 Then tableFontSize = 11
        SaveSettingCached "TableFormat", "FontSize", CStr(tableFontSize)

        Dim inputAlign As String
        inputAlign = InputBox("Perataan Teks Isi Tabel:" & vbCrLf & _
                              "C = Center (Tengah)" & vbCrLf & _
                              "J = Justify (Rata Kiri-Kanan)" & vbCrLf & _
                              "L = Left (Rata Kiri)" & vbCrLf & _
                              "K = Keep (Pertahankan perataan saat ini)" & vbCrLf & vbCrLf & _
                              "Pilihan saat ini (Enter untuk pakai nilai terakhir):", "Alignment Teks", savedAlign)
        If StrPtr(inputAlign) = 0 Then Exit Sub

        alignKey = UCase$(Left$(Trim$(inputAlign), 1))
        If InStr("CJLK", alignKey) = 0 Or Len(alignKey) = 0 Then alignKey = savedAlign
        SaveSettingCached "TableFormat", "Alignment", alignKey

        Dim inputSpacing As String
        inputSpacing = InputBox("Spasi Baris / Line Spacing Tabel:" & vbCrLf & _
                                "1.5  = Spasi 1.5 (Rekomendasi Skripsi & Laporan)" & vbCrLf & _
                                "1.0  = Spasi 1.0 (Single / Rapat)" & vbCrLf & _
                                "1.15 = Spasi 1.15" & vbCrLf & _
                                "K    = Keep (Pertahankan spasi saat ini)" & vbCrLf & vbCrLf & _
                                "Pilihan saat ini (Enter untuk default " & savedLineSpacing & "):", "Line Spacing Tabel", savedLineSpacing)
        If StrPtr(inputSpacing) = 0 Then Exit Sub

        lineSpacingKey = Trim$(inputSpacing)
        If Len(lineSpacingKey) = 0 Then lineSpacingKey = savedLineSpacing
        SaveSettingCached "TableFormat", "LineSpacing", lineSpacingKey
    End If

    CatatMacroTerakhir "FormatTabelTeknik"

    Dim ownUndo As Boolean
    Dim fastActive As Boolean
    Dim origAutoFit As Boolean
    Dim autoFitApplied As Boolean

    ownUndo = BeginUndoGroup("Format Tabel Teknik (BJ 41)")
    BeginFastMode True, "Memformat Tabel Teknik (BJ 41)..."
    fastActive = True

    On Error GoTo CleanUpTable
    origAutoFit = tbl.AllowAutoFit
    tbl.AllowAutoFit = False

    On Error Resume Next

    ' 1. Pengaturan Container & Padding Cepat (Langsung pada objek Table)
    tbl.Spacing = 0
    tbl.Rows.Alignment = wdAlignRowCenter
    tbl.Rows.AllowBreakAcrossPages = False
    tbl.TopPadding = CentimetersToPoints(0.12)
    tbl.BottomPadding = CentimetersToPoints(0.12)
    tbl.LeftPadding = CentimetersToPoints(0.18)
    tbl.RightPadding = CentimetersToPoints(0.18)

    ' 2. Format Body Tabel secara batch via tbl.Range
    tbl.Borders.Enable = False
    With tbl.Range
        .Shading.BackgroundPatternColor = wdColorAutomatic
        .ParagraphFormat.Shading.BackgroundPatternColor = wdColorAutomatic
        .Font.Shading.BackgroundPatternColor = wdColorAutomatic
        .Font.Size = tableFontSize
        .Cells.VerticalAlignment = wdCellAlignVerticalCenter

        Select Case alignKey
            Case "J": .ParagraphFormat.Alignment = wdAlignParagraphJustify
            Case "C": .ParagraphFormat.Alignment = wdAlignParagraphCenter
            Case "L": .ParagraphFormat.Alignment = wdAlignParagraphLeft
        End Select

        ApplyLineSpacing .ParagraphFormat, lineSpacingKey
    End With

    ' 3. Format Header Row (Baris 1)
    Dim savedHeaderHex As String, savedHeaderFgHex As String
    savedHeaderHex = GetSettingCached("TableFormat", "HeaderColor", "E0C679")
    savedHeaderFgHex = GetSettingCached("TableFormat", "HeaderFontColor", "000000")

    Dim hdrBgClr As Long, hdrFgClr As Long
    hdrBgClr = HexToLongColor(savedHeaderHex, RGB(224, 198, 121))
    If UCase$(Trim$(savedHeaderFgHex)) = "AUTO" Then
        hdrFgClr = wdColorAutomatic
    Else
        hdrFgClr = HexToLongColor(savedHeaderFgHex, RGB(0, 0, 0))
    End If

    If HasUniformRows(tbl) Then
        With tbl.Rows(1)
            .HeadingFormat = True
            .Range.Shading.BackgroundPatternColor = hdrBgClr
            .Range.Font.Color = hdrFgClr
            .Range.Font.Bold = True
            .Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
            ApplyLineSpacing .Range.ParagraphFormat, lineSpacingKey
            .Borders(wdBorderTop).LineStyle = wdLineStyleSingle
            .Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
        End With
    Else
        FormatRow1MergedSafe tbl, hdrBgClr, hdrFgClr, True, False, "", 0, wdAlignParagraphCenter, -1, 0, 0, lineSpacingKey, wdLineStyleSingle, -1, wdColorAutomatic, True
    End If

    ' 4. AutoFit Content
    tbl.AutoFitBehavior wdAutoFitContent
    autoFitApplied = True

    ' 5. Deteksi Page Split Cerdas O(P log N)
    UpdateFastStatus "Mendeteksi batas halaman tabel..."
    ApplyPageBreakBottomBorders tbl

    ' 6. Border bawah pada baris terakhir tabel
    If HasUniformRows(tbl) Then
        tbl.Rows(tbl.Rows.Count).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
    Else
        ApplyLastRowBottomBorderMergedSafe tbl, wdLineStyleSingle, -1
    End If

CleanUpTable:
    On Error Resume Next
    If Not autoFitApplied Then
        tbl.AllowAutoFit = origAutoFit
    End If
    If fastActive Then EndFastMode
    EndUndoGroup ownUndo
End Sub

' ==============================================================================
' 2. FORMAT TABEL AKADEMIK APA 7TH EDITION
'    (3 Garis Horizontal: Atas, Bawah Header, dan Bawah Tabel. Tanpa Garis Vertikal)
' ==============================================================================
Sub FormatTabelAPA()
    Dim tbl As Table
    Set tbl = GetActiveTable("Format Tabel APA")
    If tbl Is Nothing Then Exit Sub

    CatatMacroTerakhir "FormatTabelAPA"

    Dim ownUndo As Boolean
    Dim fastActive As Boolean
    Dim origAutoFit As Boolean
    Dim autoFitApplied As Boolean

    ownUndo = BeginUndoGroup("Format Tabel APA 7th")
    BeginFastMode True, "Memformat Tabel APA 7th..."
    fastActive = True

    On Error GoTo CleanUpAPA
    origAutoFit = tbl.AllowAutoFit
    tbl.AllowAutoFit = False

    On Error Resume Next
    tbl.Spacing = 0
    tbl.Rows.Alignment = wdAlignRowCenter
    tbl.Rows.AllowBreakAcrossPages = False

    tbl.Borders.Enable = False
    tbl.TopPadding = CentimetersToPoints(0.12)
    tbl.BottomPadding = CentimetersToPoints(0.12)
    tbl.LeftPadding = CentimetersToPoints(0.18)
    tbl.RightPadding = CentimetersToPoints(0.18)

    With tbl.Range
        .Shading.BackgroundPatternColor = wdColorAutomatic
        .ParagraphFormat.Shading.BackgroundPatternColor = wdColorAutomatic
        .Font.Shading.BackgroundPatternColor = wdColorAutomatic
        .Cells.VerticalAlignment = wdCellAlignVerticalCenter
        .ParagraphFormat.LineSpacingRule = wdLineSpace1pt5
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
    End With

    ' Header Row: Top line (1.0pt) & Bottom line (0.5pt), Bold, 1.5 Line Spacing
    If HasUniformRows(tbl) Then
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

        With tbl.Rows(tbl.Rows.Count)
            .Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
            .Borders(wdBorderBottom).LineWidth = wdLineWidth100pt
        End With
    Else
        Dim c As Cell
        Dim maxRow As Long
        maxRow = GetMaxRowIndex(tbl)
        For Each c In tbl.Range.Cells
            If c.RowIndex = 1 Then
                c.Range.Font.Bold = True
                c.Range.ParagraphFormat.LineSpacingRule = wdLineSpace1pt5
                c.Range.ParagraphFormat.SpaceBefore = 0
                c.Range.ParagraphFormat.SpaceAfter = 0
                c.Borders(wdBorderTop).LineStyle = wdLineStyleSingle
                c.Borders(wdBorderTop).LineWidth = wdLineWidth100pt
                c.Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
                c.Borders(wdBorderBottom).LineWidth = wdLineWidth050pt
            End If
            If c.RowIndex = maxRow Then
                c.Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
                c.Borders(wdBorderBottom).LineWidth = wdLineWidth100pt
            End If
        Next c
    End If

    tbl.AutoFitBehavior wdAutoFitContent
    autoFitApplied = True

CleanUpAPA:
    On Error Resume Next
    If Not autoFitApplied Then
        tbl.AllowAutoFit = origAutoFit
    End If
    If fastActive Then EndFastMode
    EndUndoGroup ownUndo
End Sub

' ==============================================================================
' 3. UTILITY TABEL LAINNYA
' ==============================================================================
Sub KunciBarisTabel()
    Dim tbl As Table
    Set tbl = GetActiveTable("Kunci Baris")
    If tbl Is Nothing Then Exit Sub

    CatatMacroTerakhir "KunciBarisTabel"

    Dim ownUndo As Boolean
    Dim fastActive As Boolean
    Dim origAutoFit As Boolean

    ownUndo = BeginUndoGroup("Kunci Baris Tabel")
    BeginFastMode True, "Mengunci baris tabel..."
    fastActive = True

    On Error GoTo CleanUpKunci
    origAutoFit = tbl.AllowAutoFit
    tbl.AllowAutoFit = False

    On Error Resume Next
    tbl.Rows.AllowBreakAcrossPages = False
    If HasUniformRows(tbl) Then
        tbl.Rows(1).HeadingFormat = True
    End If

CleanUpKunci:
    On Error Resume Next
    tbl.AllowAutoFit = origAutoFit
    If fastActive Then EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0

    If Not isRepeatExecution And Not isSilentExecution Then
        MsgBox "Baris tabel berhasil dikunci agar tidak terpotong halaman dan judul akan berulang otomatis jika bersambung.", vbInformation, "Tabel Dikunci"
    End If
End Sub

Sub AutoFitTabelLebarHalaman()
    Dim tbl As Table
    Set tbl = GetActiveTable("AutoFit Tabel")
    If tbl Is Nothing Then Exit Sub

    CatatMacroTerakhir "AutoFitTabelLebarHalaman"

    Dim ownUndo As Boolean
    Dim fastActive As Boolean

    ownUndo = BeginUndoGroup("AutoFit Tabel Margin")
    BeginFastMode True, "Menyesuaikan lebar tabel..."
    fastActive = True

    On Error GoTo CleanUpAutoFit
    tbl.AutoFitBehavior wdAutoFitWindow

CleanUpAutoFit:
    On Error Resume Next
    If fastActive Then EndFastMode
    EndUndoGroup ownUndo
End Sub

Sub TambahZebraShadingTabel()
    Dim tbl As Table
    Set tbl = GetActiveTable("Zebra Shading")
    If tbl Is Nothing Then Exit Sub

    CatatMacroTerakhir "TambahZebraShadingTabel"

    Dim ownUndo As Boolean
    Dim fastActive As Boolean
    Dim origAutoFit As Boolean

    ownUndo = BeginUndoGroup("Zebra Shading Tabel")
    BeginFastMode True, "Menerapkan zebra shading..."
    fastActive = True

    On Error GoTo CleanUpZebra
    origAutoFit = tbl.AllowAutoFit
    tbl.AllowAutoFit = False

    On Error Resume Next
    Dim zebraClr As Long
    zebraClr = RGB(245, 245, 247)

    If HasUniformRows(tbl) Then
        Dim r As Long
        For r = 2 To tbl.Rows.Count
            If r Mod 2 = 1 Then
                tbl.Rows(r).Shading.BackgroundPatternColor = zebraClr
            Else
                tbl.Rows(r).Shading.BackgroundPatternColor = wdColorAutomatic
            End If
        Next r
    Else
        Dim c As Cell
        For Each c In tbl.Range.Cells
            If c.RowIndex >= 2 Then
                If c.RowIndex Mod 2 = 1 Then
                    c.Shading.BackgroundPatternColor = zebraClr
                Else
                    c.Shading.BackgroundPatternColor = wdColorAutomatic
                End If
            End If
        Next c
    End If

CleanUpZebra:
    On Error Resume Next
    tbl.AllowAutoFit = origAutoFit
    If fastActive Then EndFastMode
    EndUndoGroup ownUndo
End Sub

Sub SetSpasiTabel15()
    SetTableLineSpacingCommand "SetSpasiTabel15", "Spasi Tabel 1.5", wdLineSpace1pt5, _
                               "Spasi baris tabel berhasil diubah menjadi 1.5 baris.", "Spasi Tabel 1.5"
End Sub

Sub SetSpasiTabel10()
    SetTableLineSpacingCommand "SetSpasiTabel10", "Spasi Tabel 1.0", wdLineSpaceSingle, _
                               "Spasi baris tabel berhasil diubah menjadi 1.0 baris.", "Spasi Tabel 1.0"
End Sub

Private Sub SetTableLineSpacingCommand(ByVal macroName As String, ByVal undoLabel As String, _
                                       ByVal lsRule As Long, ByVal doneStatus As String, ByVal warnTitle As String)
    Dim tbl As Table
    Set tbl = GetActiveTable(warnTitle)
    If tbl Is Nothing Then Exit Sub

    CatatMacroTerakhir macroName

    Dim ownUndo As Boolean
    Dim fastActive As Boolean
    Dim origAutoFit As Boolean

    ownUndo = BeginUndoGroup(undoLabel)
    BeginFastMode True, "Mengatur " & LCase$(undoLabel) & "..."
    fastActive = True

    On Error GoTo CleanUpSpacing
    origAutoFit = tbl.AllowAutoFit
    tbl.AllowAutoFit = False

    On Error Resume Next
    With tbl.Range.ParagraphFormat
        .LineSpacingRule = lsRule
        .SpaceBefore = 0
        .SpaceAfter = 0
    End With

CleanUpSpacing:
    On Error Resume Next
    tbl.AllowAutoFit = origAutoFit
    If fastActive Then EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0

    If Not isRepeatExecution And Not isSilentExecution Then
        Application.StatusBar = doneStatus
    End If
End Sub

' ==============================================================================
' 4. GANTI WARNA HEADER TABEL & SISTEM PRESET STYLE TABEL (COPY / APPLY / RESET)
' ==============================================================================
Sub UbahWarnaHeaderTabel()
    Dim tbl As Table
    Set tbl = GetActiveTable("Warna Header Tabel")
    If tbl Is Nothing Then Exit Sub

    Dim savedHeaderHex As String
    Dim savedHeaderFgHex As String
    savedHeaderHex = GetSettingCached("TableFormat", "HeaderColor", "E0C679")
    savedHeaderFgHex = GetSettingCached("TableFormat", "HeaderFontColor", "000000")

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

        SaveSettingCached "TableFormat", "HeaderColor", newBgHex
        SaveSettingCached "TableFormat", "HeaderFontColor", newFgHex
    End If

    CatatMacroTerakhir "UbahWarnaHeaderTabel"

    Dim ownUndo As Boolean
    Dim fastActive As Boolean
    Dim origAutoFit As Boolean

    ownUndo = BeginUndoGroup("Ubah Warna Header Tabel")
    BeginFastMode True, "Mengubah warna header tabel..."
    fastActive = True

    On Error GoTo CleanUpHeaderColor
    origAutoFit = tbl.AllowAutoFit
    tbl.AllowAutoFit = False

    On Error Resume Next
    If HasUniformRows(tbl) Then
        With tbl.Rows(1).Range
            .Shading.BackgroundPatternColor = bgColor
            .Font.Color = fgColor
        End With
    Else
        Dim c As Cell
        For Each c In tbl.Range.Cells
            If c.RowIndex = 1 Then
                c.Range.Shading.BackgroundPatternColor = bgColor
                c.Range.Font.Color = fgColor
            End If
        Next c
    End If

CleanUpHeaderColor:
    On Error Resume Next
    tbl.AllowAutoFit = origAutoFit
    If fastActive Then EndFastMode
    EndUndoGroup ownUndo
End Sub

Sub SimpanPresetTabel()
    Dim tbl As Table
    Set tbl = GetActiveTable("Simpan Preset Tabel", "Kursor harus berada di dalam tabel yang style-nya ingin disalin/disimpan!")
    If tbl Is Nothing Then Exit Sub

    Dim slotList As String
    Dim sIdx As Long
    Dim sName As String
    slotList = ""
    For sIdx = 1 To 5
        sName = GetSettingCached("TablePreset" & CStr(sIdx), "Name", "")
        If Len(Trim$(sName)) = 0 Then sName = "(Kosong)"
        slotList = slotList & CStr(sIdx) & " = " & sName & vbCrLf
    Next sIdx

    Dim slotChoice As String
    slotChoice = InputBox( _
        "=== SIMPAN / COPY STYLE, LEBAR & BENTUK TABEL ===" & vbCrLf & _
        "Menyalin lengkap: Warna, Font, Border, Spasi, Lebar Kolom, Tinggi Baris," & vbCrLf & _
        "Alignment per Kolom, serta Struktur Merge (Header/Isi) ke Slot 1 - 5." & vbCrLf & vbCrLf & _
        slotList & vbCrLf & _
        "Masukkan angka slot (1 - 5):", "Simpan Preset Tabel", "1")
    If StrPtr(slotChoice) = 0 Then Exit Sub
    slotChoice = Trim$(slotChoice)

    If slotChoice <> "1" And slotChoice <> "2" And slotChoice <> "3" And slotChoice <> "4" And slotChoice <> "5" Then
        MsgBox "Slot tidak valid! Pilih angka 1 sampai 5.", vbExclamation, "Simpan Preset Tabel"
        Exit Sub
    End If

    Dim defaultName As String
    defaultName = GetSettingCached("TablePreset" & slotChoice, "Name", "")
    If Len(Trim$(defaultName)) = 0 Then defaultName = "Style Tabel " & slotChoice

    Dim presetName As String
    presetName = InputBox("Beri nama untuk Preset Slot " & slotChoice & ":", "Nama Preset Tabel", defaultName)
    If StrPtr(presetName) = 0 Then Exit Sub
    presetName = Trim$(presetName)
    If Len(presetName) = 0 Then presetName = defaultName

    Dim gridColsStr As String, gridColCount As Long, srcRowCount As Long, hdrRowCount As Long
    Dim mergeMapStr As String, hdrMergeMapStr As String, hdrHeightsStr As String
    Dim bodyRowH As Single, bodyRowHRule As Long
    ExtractTableBlueprintXml tbl, gridColsStr, gridColCount, srcRowCount, hdrRowCount, _
                             mergeMapStr, hdrMergeMapStr, hdrHeightsStr, bodyRowH, bodyRowHRule

    Dim bodySampleRow As Long
    bodySampleRow = hdrRowCount + 1
    If bodySampleRow > srcRowCount Then bodySampleRow = srcRowCount
    If bodySampleRow < 1 Then bodySampleRow = 1

    Dim hdrCell As Cell, bodyCell As Cell, row3Cell As Cell
    Set hdrCell = GetRowFirstCell(tbl, 1)
    Set bodyCell = GetRowFirstCell(tbl, bodySampleRow)
    If bodyCell Is Nothing Then Set bodyCell = hdrCell

    Dim colAlignsStr As String
    colAlignsStr = ExtractColumnAlignments(tbl, bodySampleRow, gridColCount)

    Dim hdrCellRng As Range, bodyCellRng As Range
    Set hdrCellRng = hdrCell.Range
    Set bodyCellRng = bodyCell.Range

    On Error Resume Next
    Dim tblStyleName As String
    tblStyleName = ""
    tblStyleName = tbl.Style.NameLocal

    Dim tblSpacing As Single
    tblSpacing = tbl.Spacing
    If tblSpacing < 0 Or tblSpacing > 50 Or tblSpacing = wdUndefined Then tblSpacing = 0

    Dim allowAutoFit As Long
    allowAutoFit = IIf(tbl.AllowAutoFit, 1, 0)

    Dim prefWidthType As Long, prefWidth As Single
    prefWidthType = tbl.PreferredWidthType
    If prefWidthType < 1 Or prefWidthType > 3 Or prefWidthType = wdUndefined Then prefWidthType = wdPreferredWidthAuto
    prefWidth = tbl.PreferredWidth
    If prefWidth < 0 Or prefWidth > 2000 Or prefWidth = wdUndefined Then prefWidth = 0

    Dim hdrBg As Long, hdrParaBg As Long, hdrFontBg As Long
    hdrBg = hdrCellRng.Shading.BackgroundPatternColor
    If hdrBg = wdUndefined Then hdrBg = tbl.Rows(1).Shading.BackgroundPatternColor
    hdrParaBg = hdrCellRng.Paragraphs(1).Shading.BackgroundPatternColor
    hdrFontBg = hdrCellRng.Font.Shading.BackgroundPatternColor

    Dim hdrFg As Long
    hdrFg = hdrCellRng.Font.Color

    Dim hdrBold As Long, hdrItalic As Long
    hdrBold = hdrCellRng.Font.Bold
    If hdrBold = wdUndefined Then hdrBold = True
    hdrItalic = hdrCellRng.Font.Italic
    If hdrItalic = wdUndefined Then hdrItalic = False

    Dim hdrFontName As String
    hdrFontName = SafeFontName(hdrCellRng, "Times New Roman")
    Dim hdrFontSize As Single
    hdrFontSize = SafeFontSize(hdrCellRng, 11)
    Dim hdrAlign As Long
    hdrAlign = SafeAlign(hdrCellRng, wdAlignParagraphCenter)
    Dim hdrVertAlign As Long
    hdrVertAlign = hdrCell.VerticalAlignment
    If hdrVertAlign < 0 Or hdrVertAlign > 3 Or hdrVertAlign = wdUndefined Then hdrVertAlign = wdCellAlignVerticalCenter
    Dim hdrSpaceBefore As Single, hdrSpaceAfter As Single
    hdrSpaceBefore = hdrCellRng.ParagraphFormat.SpaceBefore
    hdrSpaceAfter = hdrCellRng.ParagraphFormat.SpaceAfter
    If hdrSpaceBefore < 0 Or hdrSpaceBefore > 200 Or hdrSpaceBefore = wdUndefined Then hdrSpaceBefore = 0
    If hdrSpaceAfter < 0 Or hdrSpaceAfter > 200 Or hdrSpaceAfter = wdUndefined Then hdrSpaceAfter = 0

    Dim bodyFontName As String
    bodyFontName = SafeFontName(bodyCellRng, "Times New Roman")
    Dim bodyFontSize As Single
    bodyFontSize = SafeFontSize(bodyCellRng, 11)
    Dim bodyBold As Long, bodyItalic As Long
    bodyBold = bodyCellRng.Font.Bold
    If bodyBold = wdUndefined Then bodyBold = False
    bodyItalic = bodyCellRng.Font.Italic
    If bodyItalic = wdUndefined Then bodyItalic = False

    Dim bodyBg As Long, bodyParaBg As Long, bodyFontBg As Long
    bodyBg = bodyCellRng.Shading.BackgroundPatternColor
    bodyParaBg = bodyCellRng.Paragraphs(1).Shading.BackgroundPatternColor
    bodyFontBg = bodyCellRng.Font.Shading.BackgroundPatternColor
    Dim bodyFg As Long
    bodyFg = bodyCellRng.Font.Color
    Dim bodyAlign As Long
    bodyAlign = SafeAlign(bodyCellRng, wdAlignParagraphLeft)
    Dim bodyVertAlign As Long
    bodyVertAlign = bodyCell.VerticalAlignment
    If bodyVertAlign < 0 Or bodyVertAlign > 3 Or bodyVertAlign = wdUndefined Then bodyVertAlign = wdCellAlignVerticalCenter

    Dim bodyLeftIndent As Single, bodyRightIndent As Single, bodyFirstIndent As Single
    Dim bodySpaceBefore As Single, bodySpaceAfter As Single
    bodyLeftIndent = bodyCellRng.ParagraphFormat.LeftIndent
    bodyRightIndent = bodyCellRng.ParagraphFormat.RightIndent
    bodyFirstIndent = bodyCellRng.ParagraphFormat.FirstLineIndent
    bodySpaceBefore = bodyCellRng.ParagraphFormat.SpaceBefore
    bodySpaceAfter = bodyCellRng.ParagraphFormat.SpaceAfter
    If bodyLeftIndent < -200 Or bodyLeftIndent > 200 Or bodyLeftIndent = wdUndefined Then bodyLeftIndent = 0
    If bodyRightIndent < -200 Or bodyRightIndent > 200 Or bodyRightIndent = wdUndefined Then bodyRightIndent = 0
    If bodyFirstIndent < -200 Or bodyFirstIndent > 200 Or bodyFirstIndent = wdUndefined Then bodyFirstIndent = 0
    If bodySpaceBefore < 0 Or bodySpaceBefore > 200 Or bodySpaceBefore = wdUndefined Then bodySpaceBefore = 0
    If bodySpaceAfter < 0 Or bodySpaceAfter > 200 Or bodySpaceAfter = wdUndefined Then bodySpaceAfter = 0

    Dim lsRule As Long
    lsRule = bodyCellRng.ParagraphFormat.LineSpacingRule
    If lsRule < 0 Or lsRule > 5 Then lsRule = wdLineSpace1pt5
    Dim lsVal As Single
    lsVal = bodyCellRng.ParagraphFormat.LineSpacing
    If lsVal <= 0 Or lsVal > 1000 Then lsVal = 18

    Dim lastRowCell As Cell, hdrLastCell As Cell
    Set lastRowCell = GetLastRowFirstCell(tbl)
    Set hdrLastCell = GetRowLastCell(tbl, 1)

    Dim bTop As Long, bHdrBot As Long, bBot As Long, bLeft As Long, bRight As Long, bInH As Long, bInV As Long
    Dim bTopW As Long, bHdrBotW As Long, bBotW As Long, bLeftW As Long, bRightW As Long, bInHW As Long, bInVW As Long
    Dim bClrHex As String

    bTop = SafeBorderStyle(tbl.Borders(wdBorderTop), hdrCell.Borders(wdBorderTop), wdLineStyleSingle)
    bHdrBot = SafeBorderStyle(tbl.Rows(1).Borders(wdBorderBottom), hdrCell.Borders(wdBorderBottom), wdLineStyleSingle)
    bBot = SafeBorderStyle(tbl.Borders(wdBorderBottom), lastRowCell.Borders(wdBorderBottom), wdLineStyleSingle)
    bLeft = SafeBorderStyle(tbl.Borders(wdBorderLeft), hdrCell.Borders(wdBorderLeft), wdLineStyleNone)
    bRight = SafeBorderStyle(tbl.Borders(wdBorderRight), hdrLastCell.Borders(wdBorderRight), wdLineStyleNone)
    bInH = SafeBorderStyle(tbl.Borders(wdBorderHorizontal), bodyCellRng.Borders(wdBorderTop), wdLineStyleNone)
    bInV = SafeBorderStyle(tbl.Borders(wdBorderVertical), bodyCellRng.Borders(wdBorderLeft), wdLineStyleNone)

    bTopW = SafeBorderWidth(tbl.Borders(wdBorderTop), hdrCell.Borders(wdBorderTop), wdLineWidth050pt)
    bHdrBotW = SafeBorderWidth(tbl.Rows(1).Borders(wdBorderBottom), hdrCell.Borders(wdBorderBottom), wdLineWidth050pt)
    bBotW = SafeBorderWidth(tbl.Borders(wdBorderBottom), lastRowCell.Borders(wdBorderBottom), wdLineWidth050pt)
    bLeftW = SafeBorderWidth(tbl.Borders(wdBorderLeft), hdrCell.Borders(wdBorderLeft), wdLineWidth050pt)
    bRightW = SafeBorderWidth(tbl.Borders(wdBorderRight), hdrLastCell.Borders(wdBorderRight), wdLineWidth050pt)
    bInHW = SafeBorderWidth(tbl.Borders(wdBorderHorizontal), bodyCellRng.Borders(wdBorderTop), wdLineWidth050pt)
    bInVW = SafeBorderWidth(tbl.Borders(wdBorderVertical), bodyCellRng.Borders(wdBorderLeft), wdLineWidth050pt)

    bClrHex = SafeBorderColor(tbl.Borders(wdBorderTop), hdrCell.Borders(wdBorderTop))

    Dim tblAlign As Long
    tblAlign = tbl.Rows.Alignment
    If tblAlign < 0 Or tblAlign > 2 Or tblAlign = wdUndefined Then tblAlign = wdAlignRowCenter

    Dim padTop As Single, padBot As Single, padLeft As Single, padRight As Single
    padTop = tbl.TopPadding
    padBot = tbl.BottomPadding
    padLeft = tbl.LeftPadding
    padRight = tbl.RightPadding
    If padTop < 0 Or padTop > 100 Or padTop = wdUndefined Then padTop = bodyCell.TopPadding
    If padBot < 0 Or padBot > 100 Or padBot = wdUndefined Then padBot = bodyCell.BottomPadding
    If padLeft < 0 Or padLeft > 100 Or padLeft = wdUndefined Then padLeft = bodyCell.LeftPadding
    If padRight < 0 Or padRight > 100 Or padRight = wdUndefined Then padRight = bodyCell.RightPadding
    If padTop < 0 Or padTop > 100 Or padTop = wdUndefined Then padTop = CentimetersToPoints(0.12)
    If padBot < 0 Or padBot > 100 Or padBot = wdUndefined Then padBot = CentimetersToPoints(0.12)
    If padLeft < 0 Or padLeft > 100 Or padLeft = wdUndefined Then padLeft = CentimetersToPoints(0.18)
    If padRight < 0 Or padRight > 100 Or padRight = wdUndefined Then padRight = CentimetersToPoints(0.18)

    Dim zebraHex As String, zebraParaHex As String, zebraFontHex As String
    zebraHex = "AUTO"
    zebraParaHex = "AUTO"
    zebraFontHex = "AUTO"
    Set row3Cell = GetRowFirstCell(tbl, 3)
    If Not row3Cell Is Nothing Then
        Dim r3Bg As Long, r3ParaBg As Long, r3FontBg As Long
        r3Bg = row3Cell.Shading.BackgroundPatternColor
        If r3Bg <> wdColorAutomatic And r3Bg <> wdUndefined And r3Bg <> bodyBg Then
            zebraHex = LongColorToHex(r3Bg)
        End If
        r3ParaBg = row3Cell.Range.Paragraphs(1).Shading.BackgroundPatternColor
        If r3ParaBg <> wdColorAutomatic And r3ParaBg <> wdUndefined And r3ParaBg <> bodyParaBg Then
            zebraParaHex = LongColorToHex(r3ParaBg)
        End If
        r3FontBg = row3Cell.Range.Font.Shading.BackgroundPatternColor
        If r3FontBg <> wdColorAutomatic And r3FontBg <> wdUndefined And r3FontBg <> bodyFontBg Then
            zebraFontHex = LongColorToHex(r3FontBg)
        End If
    End If
    On Error GoTo 0

    Dim sectionName As String
    sectionName = "TablePreset" & slotChoice
    PreloadSettingsSection sectionName

    SaveSettingCached sectionName, "Name", presetName
    SaveSettingCached sectionName, "TableStyle", tblStyleName
    SaveSettingCached sectionName, "TableSpacing", CStr(tblSpacing)
    SaveSettingCached sectionName, "AllowAutoFit", CStr(allowAutoFit)
    SaveSettingCached sectionName, "PrefWidthType", CStr(prefWidthType)
    SaveSettingCached sectionName, "PrefWidth", CStr(prefWidth)
    SaveSettingCached sectionName, "HeaderBg", LongColorToHex(hdrBg)
    SaveSettingCached sectionName, "HeaderParaBg", LongColorToHex(hdrParaBg)
    SaveSettingCached sectionName, "HeaderFontBg", LongColorToHex(hdrFontBg)
    SaveSettingCached sectionName, "HeaderFg", LongColorToHex(hdrFg)
    SaveSettingCached sectionName, "HeaderBold", CStr(IIf(hdrBold <> 0, 1, 0))
    SaveSettingCached sectionName, "HeaderItalic", CStr(IIf(hdrItalic <> 0, 1, 0))
    SaveSettingCached sectionName, "HeaderFontName", hdrFontName
    SaveSettingCached sectionName, "HeaderFontSize", CStr(hdrFontSize)
    SaveSettingCached sectionName, "HeaderAlign", CStr(hdrAlign)
    SaveSettingCached sectionName, "HeaderVertAlign", CStr(hdrVertAlign)
    SaveSettingCached sectionName, "HeaderSpaceBefore", CStr(hdrSpaceBefore)
    SaveSettingCached sectionName, "HeaderSpaceAfter", CStr(hdrSpaceAfter)
    SaveSettingCached sectionName, "BodyFontName", bodyFontName
    SaveSettingCached sectionName, "BodyFontSize", CStr(bodyFontSize)
    SaveSettingCached sectionName, "BodyBold", CStr(IIf(bodyBold <> 0, 1, 0))
    SaveSettingCached sectionName, "BodyItalic", CStr(IIf(bodyItalic <> 0, 1, 0))
    SaveSettingCached sectionName, "BodyBg", LongColorToHex(bodyBg)
    SaveSettingCached sectionName, "BodyParaBg", LongColorToHex(bodyParaBg)
    SaveSettingCached sectionName, "BodyFontBg", LongColorToHex(bodyFontBg)
    SaveSettingCached sectionName, "BodyFg", LongColorToHex(bodyFg)
    SaveSettingCached sectionName, "BodyAlign", CStr(bodyAlign)
    SaveSettingCached sectionName, "BodyVertAlign", CStr(bodyVertAlign)
    SaveSettingCached sectionName, "BodyLeftIndent", CStr(bodyLeftIndent)
    SaveSettingCached sectionName, "BodyRightIndent", CStr(bodyRightIndent)
    SaveSettingCached sectionName, "BodyFirstLineIndent", CStr(bodyFirstIndent)
    SaveSettingCached sectionName, "BodySpaceBefore", CStr(bodySpaceBefore)
    SaveSettingCached sectionName, "BodySpaceAfter", CStr(bodySpaceAfter)
    SaveSettingCached sectionName, "LineSpacingRule", CStr(lsRule)
    SaveSettingCached sectionName, "LineSpacingVal", CStr(lsVal)
    SaveSettingCached sectionName, "BorderTop", CStr(bTop)
    SaveSettingCached sectionName, "BorderHeaderBottom", CStr(bHdrBot)
    SaveSettingCached sectionName, "BorderBottom", CStr(bBot)
    SaveSettingCached sectionName, "BorderLeft", CStr(bLeft)
    SaveSettingCached sectionName, "BorderRight", CStr(bRight)
    SaveSettingCached sectionName, "BorderInsideH", CStr(bInH)
    SaveSettingCached sectionName, "BorderInsideV", CStr(bInV)
    SaveSettingCached sectionName, "BorderTopWidth", CStr(bTopW)
    SaveSettingCached sectionName, "BorderHeaderBottomWidth", CStr(bHdrBotW)
    SaveSettingCached sectionName, "BorderBottomWidth", CStr(bBotW)
    SaveSettingCached sectionName, "BorderLeftWidth", CStr(bLeftW)
    SaveSettingCached sectionName, "BorderRightWidth", CStr(bRightW)
    SaveSettingCached sectionName, "BorderInsideHWidth", CStr(bInHW)
    SaveSettingCached sectionName, "BorderInsideVWidth", CStr(bInVW)
    SaveSettingCached sectionName, "BorderColor", bClrHex
    SaveSettingCached sectionName, "TableAlign", CStr(tblAlign)
    SaveSettingCached sectionName, "TopPadding", CStr(padTop)
    SaveSettingCached sectionName, "BottomPadding", CStr(padBot)
    SaveSettingCached sectionName, "LeftPadding", CStr(padLeft)
    SaveSettingCached sectionName, "RightPadding", CStr(padRight)
    SaveSettingCached sectionName, "ZebraBg", zebraHex
    SaveSettingCached sectionName, "ZebraParaBg", zebraParaHex
    SaveSettingCached sectionName, "ZebraFontBg", zebraFontHex
    SaveSettingCached sectionName, "GridCols", gridColsStr
    SaveSettingCached sectionName, "GridColCount", CStr(gridColCount)
    SaveSettingCached sectionName, "SourceRowCount", CStr(srcRowCount)
    SaveSettingCached sectionName, "HeaderRowCount", CStr(hdrRowCount)
    SaveSettingCached sectionName, "MergeMap", mergeMapStr
    SaveSettingCached sectionName, "HeaderMergeMap", hdrMergeMapStr
    SaveSettingCached sectionName, "HeaderHeights", hdrHeightsStr
    SaveSettingCached sectionName, "BodyHeight", FormatDotSingle(bodyRowH)
    SaveSettingCached sectionName, "BodyHeightRule", CStr(bodyRowHRule)
    SaveSettingCached sectionName, "ColAligns", colAlignsStr

    SaveSettingCached "TableFormat", "ActivePreset", slotChoice
    CatatMacroTerakhir "TerapkanPresetTabel"

    If Not isSilentExecution Then
        Dim mergeCount As Long
        mergeCount = CountDelimitedItems(mergeMapStr, ";")
        MsgBox "Blueprint tabel '" & presetName & "' disimpan ke Slot " & slotChoice & "!" & vbCrLf & _
               "- Kolom: " & CStr(gridColCount) & " | Baris Header: " & CStr(hdrRowCount) & " | Area Merge: " & CStr(mergeCount) & vbCrLf & vbCrLf & _
               "Cara pakai:" & vbCrLf & _
               "- Ctrl+Shift+R (atau Ctrl+Shift+B untuk banyak tabel): Terapkan ke tabel lain." & vbCrLf & _
               "- Menu Tabel -> 'Sisip Tabel Baru dari Preset': Buat tabel kosong dengan bentuk & merge persis sama.", _
               vbInformation, "Preset & Blueprint Tersimpan"
    End If
End Sub

Sub TerapkanPresetTabel()
    Dim tbl As Table
    Set tbl = GetActiveTable("Terapkan Preset Tabel")
    If tbl Is Nothing Then Exit Sub

    Dim activeSlot As String
    activeSlot = GetSettingCached("TableFormat", "ActivePreset", "0")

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
            sName = GetSettingCached("TablePreset" & CStr(sIdx), "Name", "")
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

    SaveSettingCached "TableFormat", "ActivePreset", chosenSlot

    If chosenSlot = "0" Then
        SaveSettingCached "TableFormat", "HeaderColor", "E0C679"
        SaveSettingCached "TableFormat", "HeaderFontColor", "000000"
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
    presetName = GetSettingCached(sectionName, "Name", "")
    If Len(Trim$(presetName)) = 0 Then
        If Not isSilentExecution Then
            MsgBox "Slot " & chosenSlot & " masih kosong! Simpan style tabel terlebih dahulu lewat 'Simpan / Copy Style Tabel'.", vbExclamation, "Preset Kosong"
        End If
        Exit Sub
    End If

    Dim defaultApplyMode As String
    defaultApplyMode = GetSettingCached("TableFormat", "LastApplyMode", "2")
    Dim applyMode As String
    If isRepeatExecution Or isSilentExecution Then
        applyMode = defaultApplyMode
    Else
        applyMode = InputBox( _
            "=== MODE PENERAPAN PRESET '" & presetName & "' ===" & vbCrLf & _
            "1 = Style + Lebar Kolom + Alignment Kolom (Aman, tanpa ubah merge)" & vbCrLf & _
            "2 = Style + Lebar Kolom + Merge Header (Rekomendasi jika jumlah baris beda)" & vbCrLf & _
            "3 = Style + Lebar Kolom + Semua Merge (Samakan seluruh bentuk merge)" & vbCrLf & _
            "4 = Style Visual Saja (Warna, Font, Border, Spasi — ukuran & merge tetap)" & vbCrLf & vbCrLf & _
            "Masukkan angka (1 - 4):", "Mode Penerapan Preset Tabel", defaultApplyMode)
        If StrPtr(applyMode) = 0 Then Exit Sub
        applyMode = Trim$(applyMode)
        If Len(applyMode) = 0 Then applyMode = defaultApplyMode
        If applyMode <> "1" And applyMode <> "2" And applyMode <> "3" And applyMode <> "4" Then
            MsgBox "Pilihan mode tidak valid! Masukkan angka 1 sampai 4.", vbExclamation, "Mode Penerapan Preset Tabel"
            Exit Sub
        End If
        SaveSettingCached "TableFormat", "LastApplyMode", applyMode
    End If

    CatatMacroTerakhir "TerapkanPresetTabel"
    ApplyPresetToTable tbl, chosenSlot, applyMode
End Sub

Public Sub ApplyPresetToTable(ByVal tbl As Table, ByVal chosenSlot As String, ByVal applyMode As String)
    If tbl Is Nothing Then Exit Sub
    Dim sectionName As String
    sectionName = "TablePreset" & chosenSlot
    PreloadSettingsSection sectionName
    Dim presetName As String
    presetName = GetSettingCached(sectionName, "Name", "")
    If Len(Trim$(presetName)) = 0 Then Exit Sub

    Dim tblStyleName As String, tblSpacing As Single, allowAutoFit As Boolean
    Dim prefWidthType As Long, prefWidth As Single
    Dim hdrBgHex As String, hdrParaBgHex As String, hdrFontBgHex As String, hdrFgHex As String, hdrFontName As String
    Dim hdrBold As Boolean, hdrItalic As Boolean, hdrFontSize As Single, hdrAlign As Long, hdrVertAlign As Long
    Dim hdrSpaceBefore As Single, hdrSpaceAfter As Single
    Dim bodyFontName As String, bodyFontSize As Single, bodyBold As Boolean, bodyItalic As Boolean
    Dim bodyBgHex As String, bodyParaBgHex As String, bodyFontBgHex As String, bodyFgHex As String
    Dim bodyAlign As Long, bodyVertAlign As Long
    Dim bodyLeftIndent As Single, bodyRightIndent As Single, bodyFirstIndent As Single
    Dim bodySpaceBefore As Single, bodySpaceAfter As Single
    Dim lsRule As Long, lsVal As Single
    Dim bTop As Long, bHdrBot As Long, bBot As Long, bLeft As Long, bRight As Long, bInH As Long, bInV As Long
    Dim bTopW As Long, bHdrBotW As Long, bBotW As Long, bLeftW As Long, bRightW As Long, bInHW As Long, bInVW As Long
    Dim bClrHex As String
    Dim tblAlign As Long, padTop As Single, padBot As Single, padLeft As Single, padRight As Single
    Dim zebraHex As String, zebraParaHex As String, zebraFontHex As String
    Dim gridColsStr As String, gridColCount As Long, hdrRowCount As Long
    Dim mergeMapStr As String, hdrMergeMapStr As String, hdrHeightsStr As String
    Dim bodyRowH As Single, bodyRowHRule As Long, colAlignsStr As String

    tblStyleName = GetSettingCached(sectionName, "TableStyle", "")
    tblSpacing = CSng(Val(GetSettingCached(sectionName, "TableSpacing", "0")))
    allowAutoFit = (GetSettingCached(sectionName, "AllowAutoFit", "1") = "1")
    prefWidthType = CLng(Val(GetSettingCached(sectionName, "PrefWidthType", CStr(wdPreferredWidthAuto))))
    prefWidth = CSng(Val(GetSettingCached(sectionName, "PrefWidth", "0")))

    hdrBgHex = GetSettingCached(sectionName, "HeaderBg", "E0C679")
    hdrParaBgHex = GetSettingCached(sectionName, "HeaderParaBg", "AUTO")
    hdrFontBgHex = GetSettingCached(sectionName, "HeaderFontBg", "AUTO")
    hdrFgHex = GetSettingCached(sectionName, "HeaderFg", "000000")
    hdrBold = (GetSettingCached(sectionName, "HeaderBold", "1") = "1")
    hdrItalic = (GetSettingCached(sectionName, "HeaderItalic", "0") = "1")
    hdrFontName = GetSettingCached(sectionName, "HeaderFontName", "Times New Roman")
    hdrFontSize = CSng(Val(GetSettingCached(sectionName, "HeaderFontSize", "11")))
    hdrAlign = CLng(Val(GetSettingCached(sectionName, "HeaderAlign", CStr(wdAlignParagraphCenter))))
    hdrVertAlign = CLng(Val(GetSettingCached(sectionName, "HeaderVertAlign", CStr(wdCellAlignVerticalCenter))))
    hdrSpaceBefore = CSng(Val(GetSettingCached(sectionName, "HeaderSpaceBefore", "0")))
    hdrSpaceAfter = CSng(Val(GetSettingCached(sectionName, "HeaderSpaceAfter", "0")))

    bodyFontName = GetSettingCached(sectionName, "BodyFontName", "Times New Roman")
    bodyFontSize = CSng(Val(GetSettingCached(sectionName, "BodyFontSize", "11")))
    bodyBold = (GetSettingCached(sectionName, "BodyBold", "0") = "1")
    bodyItalic = (GetSettingCached(sectionName, "BodyItalic", "0") = "1")
    bodyBgHex = GetSettingCached(sectionName, "BodyBg", "AUTO")
    bodyParaBgHex = GetSettingCached(sectionName, "BodyParaBg", "AUTO")
    bodyFontBgHex = GetSettingCached(sectionName, "BodyFontBg", "AUTO")
    bodyFgHex = GetSettingCached(sectionName, "BodyFg", "AUTO")
    bodyAlign = CLng(Val(GetSettingCached(sectionName, "BodyAlign", CStr(wdAlignParagraphLeft))))
    bodyVertAlign = CLng(Val(GetSettingCached(sectionName, "BodyVertAlign", CStr(wdCellAlignVerticalCenter))))
    bodyLeftIndent = CSng(Val(GetSettingCached(sectionName, "BodyLeftIndent", "0")))
    bodyRightIndent = CSng(Val(GetSettingCached(sectionName, "BodyRightIndent", "0")))
    bodyFirstIndent = CSng(Val(GetSettingCached(sectionName, "BodyFirstLineIndent", "0")))
    bodySpaceBefore = CSng(Val(GetSettingCached(sectionName, "BodySpaceBefore", "0")))
    bodySpaceAfter = CSng(Val(GetSettingCached(sectionName, "BodySpaceAfter", "0")))
    lsRule = CLng(Val(GetSettingCached(sectionName, "LineSpacingRule", CStr(wdLineSpace1pt5))))
    lsVal = CSng(Val(GetSettingCached(sectionName, "LineSpacingVal", "18")))

    bTop = CLng(Val(GetSettingCached(sectionName, "BorderTop", CStr(wdLineStyleSingle))))
    bHdrBot = CLng(Val(GetSettingCached(sectionName, "BorderHeaderBottom", CStr(wdLineStyleSingle))))
    bBot = CLng(Val(GetSettingCached(sectionName, "BorderBottom", CStr(wdLineStyleSingle))))
    bLeft = CLng(Val(GetSettingCached(sectionName, "BorderLeft", CStr(wdLineStyleNone))))
    bRight = CLng(Val(GetSettingCached(sectionName, "BorderRight", CStr(wdLineStyleNone))))
    bInH = CLng(Val(GetSettingCached(sectionName, "BorderInsideH", CStr(wdLineStyleNone))))
    bInV = CLng(Val(GetSettingCached(sectionName, "BorderInsideV", CStr(wdLineStyleNone))))

    bTopW = CLng(Val(GetSettingCached(sectionName, "BorderTopWidth", CStr(wdLineWidth050pt))))
    bHdrBotW = CLng(Val(GetSettingCached(sectionName, "BorderHeaderBottomWidth", CStr(wdLineWidth050pt))))
    bBotW = CLng(Val(GetSettingCached(sectionName, "BorderBottomWidth", CStr(wdLineWidth050pt))))
    bLeftW = CLng(Val(GetSettingCached(sectionName, "BorderLeftWidth", CStr(wdLineWidth050pt))))
    bRightW = CLng(Val(GetSettingCached(sectionName, "BorderRightWidth", CStr(wdLineWidth050pt))))
    bInHW = CLng(Val(GetSettingCached(sectionName, "BorderInsideHWidth", CStr(wdLineWidth050pt))))
    bInVW = CLng(Val(GetSettingCached(sectionName, "BorderInsideVWidth", CStr(wdLineWidth050pt))))

    bClrHex = GetSettingCached(sectionName, "BorderColor", "000000")
    tblAlign = CLng(Val(GetSettingCached(sectionName, "TableAlign", CStr(wdAlignRowCenter))))
    padTop = CSng(Val(GetSettingCached(sectionName, "TopPadding", CStr(CentimetersToPoints(0.12)))))
    padBot = CSng(Val(GetSettingCached(sectionName, "BottomPadding", CStr(CentimetersToPoints(0.12)))))
    padLeft = CSng(Val(GetSettingCached(sectionName, "LeftPadding", CStr(CentimetersToPoints(0.18)))))
    padRight = CSng(Val(GetSettingCached(sectionName, "RightPadding", CStr(CentimetersToPoints(0.18)))))

    zebraHex = GetSettingCached(sectionName, "ZebraBg", "AUTO")
    zebraParaHex = GetSettingCached(sectionName, "ZebraParaBg", "AUTO")
    zebraFontHex = GetSettingCached(sectionName, "ZebraFontBg", "AUTO")

    gridColsStr = GetSettingCached(sectionName, "GridCols", "")
    gridColCount = CLng(Val(GetSettingCached(sectionName, "GridColCount", "0")))
    hdrRowCount = CLng(Val(GetSettingCached(sectionName, "HeaderRowCount", "1")))
    If hdrRowCount < 1 Then hdrRowCount = 1
    mergeMapStr = GetSettingCached(sectionName, "MergeMap", "")
    hdrMergeMapStr = GetSettingCached(sectionName, "HeaderMergeMap", "")
    hdrHeightsStr = GetSettingCached(sectionName, "HeaderHeights", "")
    bodyRowH = CSng(Val(Replace(GetSettingCached(sectionName, "BodyHeight", "0"), ",", ".")))
    bodyRowHRule = CLng(Val(GetSettingCached(sectionName, "BodyHeightRule", CStr(wdRowHeightAuto))))
    colAlignsStr = GetSettingCached(sectionName, "ColAligns", "")

    Dim ownUndo As Boolean
    Dim fastActive As Boolean
    Dim origAutoFit As Boolean
    Dim autoFitApplied As Boolean

    ownUndo = BeginUndoGroup("Terapkan Preset Tabel: " & presetName)
    BeginFastMode True, "Menerapkan preset & bentuk tabel..."
    fastActive = True

    On Error GoTo CleanUpPreset
    origAutoFit = tbl.AllowAutoFit
    tbl.AllowAutoFit = False

    On Error Resume Next
    If Len(Trim$(tblStyleName)) > 0 Then
        Dim curStyleName As String
        curStyleName = ""
        curStyleName = tbl.Style.NameLocal
        If StrComp(curStyleName, tblStyleName, vbTextCompare) <> 0 Then
            tbl.Style = tblStyleName
        End If
    End If
    tbl.Spacing = tblSpacing
    tbl.Rows.Alignment = tblAlign
    tbl.Rows.AllowBreakAcrossPages = False
    If applyMode <> "4" Then
        If prefWidthType <> wdPreferredWidthAuto And prefWidth > 0 Then
            tbl.PreferredWidthType = prefWidthType
            tbl.PreferredWidth = prefWidth
        End If
    End If
    tbl.TopPadding = padTop
    tbl.BottomPadding = padBot
    tbl.LeftPadding = padLeft
    tbl.RightPadding = padRight

    ' Apply widths & row heights BEFORE merges so uniform column widths run in O(cols)
    ' and Word automatically sums merged column widths!
    If applyMode <> "4" And Len(gridColsStr) > 0 Then
        ApplyTableGridWidths tbl, gridColsStr
    End If
    If applyMode <> "4" Then
        ApplyRowHeightsFromPreset tbl, hdrHeightsStr, bodyRowH, bodyRowHRule, hdrRowCount
    End If

    If applyMode = "2" And Len(hdrMergeMapStr) > 0 Then
        ApplyTableMergeMap tbl, hdrMergeMapStr, gridColCount, hdrRowCount
    ElseIf applyMode = "3" And Len(mergeMapStr) > 0 Then
        ApplyTableMergeMap tbl, mergeMapStr, gridColCount, 0
    End If

    ' Only scan per-cell padding overrides if a sample cell actually differs from table padding
    Dim needPadReset As Boolean
    needPadReset = False
    Dim padSample1 As Cell, padSample2 As Cell
    Set padSample1 = GetRowFirstCell(tbl, 1)
    Set padSample2 = GetRowFirstCell(tbl, 2)
    If Not padSample1 Is Nothing Then
        If Abs(padSample1.TopPadding - padTop) > 0.05 Or Abs(padSample1.BottomPadding - padBot) > 0.05 Or _
           Abs(padSample1.LeftPadding - padLeft) > 0.05 Or Abs(padSample1.RightPadding - padRight) > 0.05 Then
            needPadReset = True
        End If
    End If
    If Not needPadReset And Not padSample2 Is Nothing Then
        If Abs(padSample2.TopPadding - padTop) > 0.05 Or Abs(padSample2.BottomPadding - padBot) > 0.05 Or _
           Abs(padSample2.LeftPadding - padLeft) > 0.05 Or Abs(padSample2.RightPadding - padRight) > 0.05 Then
            needPadReset = True
        End If
    End If
    If needPadReset Then
        Dim cItem As Cell
        For Each cItem In tbl.Range.Cells
            If cItem.TopPadding <> padTop Then cItem.TopPadding = padTop
            If cItem.BottomPadding <> padBot Then cItem.BottomPadding = padBot
            If cItem.LeftPadding <> padLeft Then cItem.LeftPadding = padLeft
            If cItem.RightPadding <> padRight Then cItem.RightPadding = padRight
        Next cItem
    End If

    tbl.Borders.Enable = False
    With tbl.Range
        .Shading.BackgroundPatternColor = HexToLongColor(bodyBgHex, wdColorAutomatic)
        .ParagraphFormat.Shading.BackgroundPatternColor = HexToLongColor(bodyParaBgHex, wdColorAutomatic)
        .Font.Shading.BackgroundPatternColor = HexToLongColor(bodyFontBgHex, wdColorAutomatic)
        .Font.Name = bodyFontName
        .Font.Size = bodyFontSize
        .Font.Bold = bodyBold
        .Font.Italic = bodyItalic
        If UCase$(bodyFgHex) = "AUTO" Then
            .Font.Color = wdColorAutomatic
        Else
            .Font.Color = HexToLongColor(bodyFgHex, wdColorAutomatic)
        End If
        .Cells.VerticalAlignment = bodyVertAlign
        .ParagraphFormat.Alignment = bodyAlign
        .ParagraphFormat.LeftIndent = bodyLeftIndent
        .ParagraphFormat.RightIndent = bodyRightIndent
        .ParagraphFormat.FirstLineIndent = bodyFirstIndent
        .ParagraphFormat.SpaceBefore = bodySpaceBefore
        .ParagraphFormat.SpaceAfter = bodySpaceAfter
        .ParagraphFormat.LineSpacingRule = lsRule
        If lsRule = wdLineSpaceMultiple Or lsRule = wdLineSpaceExactly Or lsRule = wdLineSpaceAtLeast Then
            .ParagraphFormat.LineSpacing = lsVal
        End If
    End With

    ' Apply per-column alignments to body rows if available
    If applyMode <> "4" And Len(colAlignsStr) > 0 Then
        ApplyColumnAlignments tbl, colAlignsStr, hdrRowCount, bodyAlign
    End If

    ' Apply ALL 6 Borders safely
    Dim bClr As Long
    bClr = HexToLongColor(bClrHex, RGB(0, 0, 0))
    ApplyBorderSafe tbl.Borders(wdBorderTop), bTop, bTopW, bClr
    ApplyBorderSafe tbl.Borders(wdBorderBottom), bBot, bBotW, bClr
    ApplyBorderSafe tbl.Borders(wdBorderLeft), bLeft, bLeftW, bClr
    ApplyBorderSafe tbl.Borders(wdBorderRight), bRight, bRightW, bClr
    ApplyBorderSafe tbl.Borders(wdBorderHorizontal), bInH, bInHW, bClr
    ApplyBorderSafe tbl.Borders(wdBorderVertical), bInV, bInVW, bClr

    ' Apply Zebra cell, paragraph & font shading if saved
    Dim hasZebra As Boolean
    hasZebra = (UCase$(zebraHex) <> "AUTO" Or UCase$(zebraParaHex) <> "AUTO" Or UCase$(zebraFontHex) <> "AUTO")
    If hasZebra Then
        Dim zebraClr As Long, zebraParaClr As Long, zebraFontClr As Long
        zebraClr = HexToLongColor(zebraHex, wdColorAutomatic)
        zebraParaClr = HexToLongColor(zebraParaHex, wdColorAutomatic)
        zebraFontClr = HexToLongColor(zebraFontHex, wdColorAutomatic)
        Dim bodyStart As Long
        bodyStart = hdrRowCount + 1

        If HasUniformRows(tbl) Then
            If tbl.Rows.Count >= bodyStart Then
                Dim rIdx As Long
                For rIdx = bodyStart To tbl.Rows.Count
                    If ((rIdx - bodyStart) Mod 2) = 1 Then
                        If UCase$(zebraHex) <> "AUTO" Then tbl.Rows(rIdx).Shading.BackgroundPatternColor = zebraClr
                        If UCase$(zebraParaHex) <> "AUTO" Then tbl.Rows(rIdx).Range.ParagraphFormat.Shading.BackgroundPatternColor = zebraParaClr
                        If UCase$(zebraFontHex) <> "AUTO" Then tbl.Rows(rIdx).Range.Font.Shading.BackgroundPatternColor = zebraFontClr
                    End If
                Next rIdx
            End If
        Else
            Dim zCell As Cell
            For Each zCell In tbl.Range.Cells
                If zCell.RowIndex >= bodyStart And (((zCell.RowIndex - bodyStart) Mod 2) = 1) Then
                    If UCase$(zebraHex) <> "AUTO" Then zCell.Shading.BackgroundPatternColor = zebraClr
                    If UCase$(zebraParaHex) <> "AUTO" Then zCell.Range.ParagraphFormat.Shading.BackgroundPatternColor = zebraParaClr
                    If UCase$(zebraFontHex) <> "AUTO" Then zCell.Range.Font.Shading.BackgroundPatternColor = zebraFontClr
                End If
            Next zCell
        End If
    End If

    ' Apply Header Rows (1 .. hdrRowCount)
    Dim hdrBgClr As Long, hdrParaBgClr As Long, hdrFontBgClr As Long, hdrFgClr As Long
    hdrBgClr = HexToLongColor(hdrBgHex, RGB(224, 198, 121))
    hdrParaBgClr = HexToLongColor(hdrParaBgHex, wdColorAutomatic)
    hdrFontBgClr = HexToLongColor(hdrFontBgHex, wdColorAutomatic)
    If UCase$(hdrFgHex) = "AUTO" Then
        hdrFgClr = wdColorAutomatic
    Else
        hdrFgClr = HexToLongColor(hdrFgHex, RGB(0, 0, 0))
    End If

    If HasUniformRows(tbl) Then
        Dim hRowIdx As Long
        Dim maxHdrIdx As Long
        maxHdrIdx = hdrRowCount
        If maxHdrIdx > tbl.Rows.Count Then maxHdrIdx = tbl.Rows.Count
        For hRowIdx = 1 To maxHdrIdx
            With tbl.Rows(hRowIdx)
                .HeadingFormat = True
                .Range.Shading.BackgroundPatternColor = hdrBgClr
                .Range.ParagraphFormat.Shading.BackgroundPatternColor = hdrParaBgClr
                .Range.Font.Shading.BackgroundPatternColor = hdrFontBgClr
                .Range.Font.Color = hdrFgClr
                .Range.Font.Bold = hdrBold
                .Range.Font.Italic = hdrItalic
                .Range.Font.Name = hdrFontName
                .Range.Font.Size = hdrFontSize
                .Range.Cells.VerticalAlignment = hdrVertAlign
                .Range.ParagraphFormat.Alignment = hdrAlign
                .Range.ParagraphFormat.SpaceBefore = hdrSpaceBefore
                .Range.ParagraphFormat.SpaceAfter = hdrSpaceAfter
                If hRowIdx = maxHdrIdx Then
                    ApplyBorderSafe .Borders(wdBorderBottom), bHdrBot, bHdrBotW, bClr
                End If
            End With
        Next hRowIdx
    Else
        FormatHeaderRowsMergedSafe tbl, hdrRowCount, hdrBgClr, hdrFgClr, hdrBold, hdrItalic, hdrFontName, hdrFontSize, _
                                   hdrAlign, hdrVertAlign, hdrSpaceBefore, hdrSpaceAfter, bHdrBot, bClr, hdrParaBgClr, hdrFontBgClr, bHdrBotW
    End If

    If applyMode <> "4" And Len(gridColsStr) > 0 Then
        tbl.AllowAutoFit = False
    Else
        tbl.AllowAutoFit = allowAutoFit
    End If
    autoFitApplied = True

CleanUpPreset:
    On Error Resume Next
    If Not autoFitApplied Then
        tbl.AllowAutoFit = origAutoFit
    End If
    If fastActive Then EndFastMode
    EndUndoGroup ownUndo
End Sub

' ==============================================================================
' 5. TABLE RANGE, MERGED-CELL & O(P log N) PAGE-BREAK HELPERS
' ==============================================================================
Private Function GetActiveTable(Optional ByVal warningTitle As String = "Peringatan Format Tabel", _
                                Optional ByVal warningMsg As String = "Kursor harus berada di dalam tabel!") As Table
    If Documents.Count = 0 Then Exit Function
    If Not Selection.Information(wdWithInTable) Then
        If Not isSilentExecution Then
            MsgBox warningMsg, vbExclamation, warningTitle
        End If
        Exit Function
    End If
    If Selection.Tables.Count > 0 Then
        Set GetActiveTable = Selection.Tables(1)
    End If
End Function

Private Function HasUniformRows(ByVal tbl As Table) As Boolean
    On Error Resume Next
    Dim r As Row
    Set r = tbl.Rows(1)
    HasUniformRows = (Err.Number = 0 And Not r Is Nothing)
    Err.Clear
    On Error GoTo 0
End Function

Private Function GetRowFirstCell(ByVal tbl As Table, ByVal rowIdx As Long) As Cell
    On Error Resume Next
    Set GetRowFirstCell = tbl.Rows(rowIdx).Cells(1)
    If Err.Number = 0 And Not GetRowFirstCell Is Nothing Then
        On Error GoTo 0
        Exit Function
    End If
    Err.Clear
    Dim c As Cell
    For Each c In tbl.Range.Cells
        If c.RowIndex = rowIdx Then
            Set GetRowFirstCell = c
            Exit For
        End If
    Next c
    On Error GoTo 0
End Function

Private Function GetRowLastCell(ByVal tbl As Table, ByVal rowIdx As Long) As Cell
    On Error Resume Next
    Set GetRowLastCell = tbl.Rows(rowIdx).Cells(tbl.Rows(rowIdx).Cells.Count)
    If Err.Number = 0 And Not GetRowLastCell Is Nothing Then
        On Error GoTo 0
        Exit Function
    End If
    Err.Clear
    Dim c As Cell
    For Each c In tbl.Range.Cells
        If c.RowIndex = rowIdx Then
            Set GetRowLastCell = c
        ElseIf c.RowIndex > rowIdx Then
            Exit For
        End If
    Next c
    On Error GoTo 0
End Function

Private Function GetLastRowFirstCell(ByVal tbl As Table) As Cell
    On Error Resume Next
    Set GetLastRowFirstCell = tbl.Rows(tbl.Rows.Count).Cells(1)
    If Err.Number = 0 And Not GetLastRowFirstCell Is Nothing Then
        On Error GoTo 0
        Exit Function
    End If
    Err.Clear
    Dim maxRow As Long
    maxRow = GetMaxRowIndex(tbl)
    Set GetLastRowFirstCell = GetRowFirstCell(tbl, maxRow)
    On Error GoTo 0
End Function

Private Function GetMaxRowIndex(ByVal tbl As Table) As Long
    On Error Resume Next
    Dim c As Cell
    Dim m As Long
    m = 1
    For Each c In tbl.Range.Cells
        If c.RowIndex > m Then m = c.RowIndex
    Next c
    GetMaxRowIndex = m
    On Error GoTo 0
End Function

Private Sub FormatRow1MergedSafe(ByVal tbl As Table, ByVal bgClr As Long, ByVal fgClr As Long, _
                                 ByVal isBold As Boolean, ByVal isItalic As Boolean, _
                                 ByVal fontName As String, ByVal fontSize As Single, _
                                 ByVal hAlign As Long, ByVal vAlign As Long, _
                                 ByVal spBefore As Single, ByVal spAfter As Single, _
                                 ByVal lineSpacingKey As String, ByVal topBorderStyle As Long, _
                                 ByVal botBorderStyle As Long, ByVal borderClr As Long, _
                                 ByVal applyTopBotSimple As Boolean, _
                                 Optional ByVal paraBgClr As Long = wdColorAutomatic, _
                                 Optional ByVal fontBgClr As Long = wdColorAutomatic, _
                                 Optional ByVal botBorderWidth As Long = wdLineWidth050pt)
    On Error Resume Next
    Dim c As Cell
    For Each c In tbl.Range.Cells
        If c.RowIndex = 1 Then
            With c.Range
                .Shading.BackgroundPatternColor = bgClr
                If Not applyTopBotSimple Then
                    .ParagraphFormat.Shading.BackgroundPatternColor = paraBgClr
                    .Font.Shading.BackgroundPatternColor = fontBgClr
                End If
                .Font.Color = fgClr
                .Font.Bold = isBold
                .Font.Italic = isItalic
                If Len(fontName) > 0 Then .Font.Name = fontName
                If fontSize > 0 Then .Font.Size = fontSize
                .ParagraphFormat.Alignment = hAlign
                If Len(lineSpacingKey) > 0 Then ApplyLineSpacing .ParagraphFormat, lineSpacingKey
                If Not applyTopBotSimple Then
                    .ParagraphFormat.SpaceBefore = spBefore
                    .ParagraphFormat.SpaceAfter = spAfter
                End If
            End With
            If vAlign >= 0 Then c.VerticalAlignment = vAlign
            If applyTopBotSimple Then
                If topBorderStyle >= 0 Then c.Borders(wdBorderTop).LineStyle = topBorderStyle
                c.Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
            Else
                ApplyBorderSafe c.Borders(wdBorderBottom), botBorderStyle, botBorderWidth, borderClr
            End If
        ElseIf c.RowIndex > 1 Then
            Exit For
        End If
    Next c
    On Error GoTo 0
End Sub

Private Sub ApplyLastRowBottomBorderMergedSafe(ByVal tbl As Table, ByVal lineStyle As Long, ByVal lineWidth As Long)
    On Error Resume Next
    Dim maxRow As Long
    maxRow = GetMaxRowIndex(tbl)
    Dim c As Cell
    For Each c In tbl.Range.Cells
        If c.RowIndex = maxRow Then
            c.Borders(wdBorderBottom).LineStyle = lineStyle
            If lineWidth > 0 Then c.Borders(wdBorderBottom).LineWidth = lineWidth
        End If
    Next c
    On Error GoTo 0
End Sub

Private Sub ApplyLineSpacing(ByVal pf As ParagraphFormat, ByVal lineSpacingKey As String)
    Select Case Replace(lineSpacingKey, ",", ".")
        Case "1.5"
            pf.LineSpacingRule = wdLineSpace1pt5
            pf.SpaceBefore = 0
            pf.SpaceAfter = 0
        Case "1.0", "1"
            pf.LineSpacingRule = wdLineSpaceSingle
            pf.SpaceBefore = 0
            pf.SpaceAfter = 0
        Case "1.15"
            pf.LineSpacingRule = wdLineSpaceMultiple
            pf.LineSpacing = LinesToPoints(1.15)
            pf.SpaceBefore = 0
            pf.SpaceAfter = 0
        Case "2.0", "2"
            pf.LineSpacingRule = wdLineSpaceDouble
            pf.SpaceBefore = 0
            pf.SpaceAfter = 0
    End Select
End Sub

' Finds page-transition rows in O(P log N) calls instead of O(N) row-by-row scans.
' Briefly enables Options.Pagination once, repaginates, probes via binary search, and restores.
Private Sub ApplyPageBreakBottomBorders(ByVal tbl As Table)
    On Error GoTo DonePageBreak
    If Not HasUniformRows(tbl) Then Exit Sub

    Dim totalRows As Long
    totalRows = tbl.Rows.Count
    If totalRows <= 1 Then Exit Sub

    Dim prevPagination As Boolean
    prevPagination = Options.Pagination
    Options.Pagination = True
    ActiveDocument.Repaginate

    Dim startPage As Long, endPage As Long
    startPage = tbl.Rows(1).Range.Information(wdActiveEndPageNumber)
    endPage = tbl.Rows(totalRows).Range.Information(wdActiveEndPageNumber)

    If startPage < endPage Then
        Dim curRow As Long, curPage As Long
        Dim lo As Long, hi As Long, mid As Long
        curRow = 1
        curPage = startPage

        Do While curPage < endPage And curRow < totalRows
            lo = curRow
            hi = totalRows - 1
            Do While lo < hi
                mid = lo + (hi - lo + 1) \ 2
                If tbl.Rows(mid).Range.Information(wdActiveEndPageNumber) <= curPage Then
                    lo = mid
                Else
                    hi = mid - 1
                End If
            Loop

            tbl.Rows(lo).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle

            curRow = lo + 1
            If curRow <= totalRows Then
                curPage = tbl.Rows(curRow).Range.Information(wdActiveEndPageNumber)
            End If
        Loop
    End If

DonePageBreak:
    On Error Resume Next
    Options.Pagination = prevPagination
    On Error GoTo 0
End Sub

' ==============================================================================
' 6. COLOR & SAFE PROPERTY HELPERS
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

' ==============================================================================
' 7. PRESET BLUEPRINT (WIDTH, ROW HEIGHT, ALIGNMENT & MERGE) HELPERS
' ==============================================================================
Private Function FormatDotSingle(ByVal valNum As Single) As String
    FormatDotSingle = Replace(Format$(valNum, "0.##"), ",", ".")
End Function

Private Function CountDelimitedItems(ByVal textVal As String, ByVal delim As String) As Long
    If Len(Trim$(textVal)) = 0 Then
        CountDelimitedItems = 0
        Exit Function
    End If
    Dim arr() As String
    arr = Split(textVal, delim)
    CountDelimitedItems = UBound(arr) - LBound(arr) + 1
End Function

Private Function ExtractTableBlueprintXml(ByVal tbl As Table, _
                                        ByRef outGridCols As String, _
                                        ByRef outGridColCount As Long, _
                                        ByRef outRowCount As Long, _
                                        ByRef outHeaderRowCount As Long, _
                                        ByRef outMergeMap As String, _
                                        ByRef outHeaderMergeMap As String, _
                                        ByRef outHeaderHeights As String, _
                                        ByRef outBodyHeight As Single, _
                                        ByRef outBodyHeightRule As Long) As Boolean
    outGridCols = ""
    outGridColCount = 0
    outRowCount = 0
    outHeaderRowCount = 1
    outMergeMap = ""
    outHeaderMergeMap = ""
    outHeaderHeights = ""
    outBodyHeight = 0
    outBodyHeightRule = wdRowHeightAuto

    On Error GoTo ErrBlueprint
    Dim xmlDoc As Object
    On Error Resume Next
    Set xmlDoc = CreateObject("MSXML2.DOMDocument.6.0")
    If xmlDoc Is Nothing Then Set xmlDoc = CreateObject("MSXML2.DOMDocument")
    On Error GoTo ErrBlueprint
    If xmlDoc Is Nothing Then Exit Function

    xmlDoc.async = False
    If Not xmlDoc.LoadXML(tbl.Range.WordOpenXML) Then Exit Function

    Dim tblNodes As Object
    Set tblNodes = xmlDoc.selectNodes("//*[local-name()='tbl']")
    If tblNodes Is Nothing Or tblNodes.Length = 0 Then Exit Function

    Dim tblNode As Object
    Set tblNode = tblNodes(0)

    ' 1. Grid columns (twips -> points)
    Dim gridNodes As Object
    Set gridNodes = tblNode.selectNodes("./*[local-name()='tblGrid']/*[local-name()='gridCol']")
    Dim colIdx As Long
    If Not gridNodes Is Nothing And gridNodes.Length > 0 Then
        outGridColCount = gridNodes.Length
        Dim gridArr() As String
        ReDim gridArr(0 To outGridColCount - 1)
        For colIdx = 0 To outGridColCount - 1
            Dim wAttr As Object
            Set wAttr = gridNodes(colIdx).selectSingleNode("@*[local-name()='w']")
            Dim ptVal As Single
            If Not wAttr Is Nothing Then
                ptVal = CSng(Val(wAttr.Text)) / 20#
            Else
                ptVal = 72#
            End If
            If ptVal <= 0 Then ptVal = 36#
            gridArr(colIdx) = FormatDotSingle(ptVal)
        Next colIdx
        outGridCols = Join$(gridArr, ";")
    End If

    If outGridColCount <= 0 Then
        outGridColCount = tbl.Columns.Count
        If outGridColCount <= 0 Then outGridColCount = 1
    End If

    ' 2. Rows, Header detection, Row Heights & Merge Rectangles
    Dim trNodes As Object
    Set trNodes = tblNode.selectNodes("./*[local-name()='tr']")
    If trNodes Is Nothing Or trNodes.Length = 0 Then Exit Function
    outRowCount = trNodes.Length

    Dim vActive() As Boolean
    Dim vStartRow() As Long
    Dim vEndCol() As Long
    Dim vLastRow() As Long
    ReDim vActive(1 To outGridColCount)
    ReDim vStartRow(1 To outGridColCount)
    ReDim vEndCol(1 To outGridColCount)
    ReDim vLastRow(1 To outGridColCount)

    Dim allMerges() As String
    Dim allCount As Long
    ReDim allMerges(0 To 63)
    allCount = 0

    Dim hdrHeightList() As String
    ReDim hdrHeightList(0 To outRowCount - 1)
    Dim hdrHeightCount As Long
    hdrHeightCount = 0

    Dim detectedHdrRows As Long
    detectedHdrRows = 0
    Dim contiguousHdr As Boolean
    contiguousHdr = True

    Dim rIdx As Long
    For rIdx = 1 To outRowCount
        Dim trNode As Object
        Set trNode = trNodes(rIdx - 1)

        Dim isTblHdr As Boolean
        isTblHdr = False
        Dim trPrNode As Object
        Set trPrNode = trNode.selectSingleNode("./*[local-name()='trPr']")
        If Not trPrNode Is Nothing Then
            Dim hdrTag As Object
            Set hdrTag = trPrNode.selectSingleNode("./*[local-name()='tblHeader']")
            If Not hdrTag Is Nothing Then isTblHdr = True

            Dim trHNode As Object
            Set trHNode = trPrNode.selectSingleNode("./*[local-name()='trHeight']")
            If Not trHNode Is Nothing Then
                Dim hValAttr As Object, hRuleAttr As Object
                Set hValAttr = trHNode.selectSingleNode("@*[local-name()='val']")
                Set hRuleAttr = trHNode.selectSingleNode("@*[local-name()='hRule']")
                Dim hPt As Single, hRuleCode As Long
                hPt = 0
                If Not hValAttr Is Nothing Then hPt = CSng(Val(hValAttr.Text)) / 20#
                hRuleCode = wdRowHeightAtLeast
                If Not hRuleAttr Is Nothing Then
                    Select Case LCase$(Trim$(hRuleAttr.Text))
                        Case "exact": hRuleCode = wdRowHeightExactly
                        Case "auto": hRuleCode = wdRowHeightAuto
                        Case Else: hRuleCode = wdRowHeightAtLeast
                    End Select
                End If
                If rIdx = 1 Or isTblHdr Then
                    hdrHeightList(hdrHeightCount) = FormatDotSingle(hPt) & "," & CStr(hRuleCode)
                    hdrHeightCount = hdrHeightCount + 1
                ElseIf outBodyHeight <= 0 Then
                    outBodyHeight = hPt
                    outBodyHeightRule = hRuleCode
                End If
            End If
        End If

        If isTblHdr And contiguousHdr Then
            detectedHdrRows = rIdx
        Else
            contiguousHdr = False
        End If

        Dim tcNodes As Object
        Set tcNodes = trNode.selectNodes("./*[local-name()='tc']")
        Dim curCol As Long
        curCol = 1

        If Not tcNodes Is Nothing Then
            Dim tcIdx As Long
            For tcIdx = 0 To tcNodes.Length - 1
                Dim tcNode As Object
                Set tcNode = tcNodes(tcIdx)

                Dim span As Long
                span = 1
                Dim gsNode As Object
                Set gsNode = tcNode.selectSingleNode("./*[local-name()='tcPr']/*[local-name()='gridSpan']/@*[local-name()='val']")
                If Not gsNode Is Nothing Then
                    span = CLng(Val(gsNode.Text))
                    If span < 1 Then span = 1
                End If

                Dim vmNode As Object
                Set vmNode = tcNode.selectSingleNode("./*[local-name()='tcPr']/*[local-name()='vMerge']")

                If Not vmNode Is Nothing Then
                    Dim vmValAttr As Object
                    Set vmValAttr = vmNode.selectSingleNode("@*[local-name()='val']")
                    Dim vmMode As String
                    vmMode = ""
                    If Not vmValAttr Is Nothing Then vmMode = LCase$(Trim$(vmValAttr.Text))

                    If vmMode = "restart" Then
                        If curCol <= outGridColCount Then
                            If vActive(curCol) Then
                                AppendMergeRect allMerges, allCount, vStartRow(curCol), curCol, vLastRow(curCol), vEndCol(curCol)
                            End If
                            vActive(curCol) = True
                            vStartRow(curCol) = rIdx
                            vEndCol(curCol) = curCol + span - 1
                            vLastRow(curCol) = rIdx
                        End If
                    Else
                        If curCol <= outGridColCount Then
                            If vActive(curCol) Then
                                vLastRow(curCol) = rIdx
                                If curCol + span - 1 > vEndCol(curCol) Then vEndCol(curCol) = curCol + span - 1
                            End If
                        End If
                    End If
                Else
                    If curCol <= outGridColCount Then
                        If vActive(curCol) Then
                            AppendMergeRect allMerges, allCount, vStartRow(curCol), curCol, vLastRow(curCol), vEndCol(curCol)
                            vActive(curCol) = False
                        End If
                    End If
                    If span > 1 Then
                        AppendMergeRect allMerges, allCount, rIdx, curCol, rIdx, curCol + span - 1
                    End If
                End If

                curCol = curCol + span
            Next tcIdx
        End If
    Next rIdx

    For colIdx = 1 To outGridColCount
        If vActive(colIdx) Then
            AppendMergeRect allMerges, allCount, vStartRow(colIdx), colIdx, vLastRow(colIdx), vEndCol(colIdx)
            vActive(colIdx) = False
        End If
    Next colIdx

    If detectedHdrRows < 1 Then detectedHdrRows = 1
    outHeaderRowCount = detectedHdrRows

    ' If any vertical merge starts on Row 1, header spans down to its end row
    Dim mIdx As Long
    For mIdx = 0 To allCount - 1
        Dim parts() As String
        parts = Split(allMerges(mIdx), ",")
        If CLng(parts(0)) = 1 And CLng(parts(2)) > outHeaderRowCount Then
            outHeaderRowCount = CLng(parts(2))
        End If
    Next mIdx

    If hdrHeightCount > 0 Then
        ReDim Preserve hdrHeightList(0 To hdrHeightCount - 1)
        outHeaderHeights = Join$(hdrHeightList, ";")
    End If

    If allCount > 0 Then
        ReDim Preserve allMerges(0 To allCount - 1)
        outMergeMap = Join$(allMerges, ";")

        Dim hdrMerges() As String
        Dim hdrMergeCount As Long
        ReDim hdrMerges(0 To allCount - 1)
        hdrMergeCount = 0
        For mIdx = 0 To allCount - 1
            parts = Split(allMerges(mIdx), ",")
            If CLng(parts(2)) <= outHeaderRowCount Then
                hdrMerges(hdrMergeCount) = allMerges(mIdx)
                hdrMergeCount = hdrMergeCount + 1
            End If
        Next mIdx
        If hdrMergeCount > 0 Then
            ReDim Preserve hdrMerges(0 To hdrMergeCount - 1)
            outHeaderMergeMap = Join$(hdrMerges, ";")
        End If
    End If

    ExtractTableBlueprintXml = True
    Exit Function

ErrBlueprint:
    ExtractTableBlueprintXml = False
End Function

Private Sub AppendMergeRect(ByRef arr() As String, ByRef countRef As Long, _
                            ByVal r1 As Long, ByVal c1 As Long, ByVal r2 As Long, ByVal c2 As Long)
    If r2 <= r1 And c2 <= c1 Then Exit Sub
    If countRef > UBound(arr) Then
        ReDim Preserve arr(0 To UBound(arr) + 64)
    End If
    arr(countRef) = CStr(r1) & "," & CStr(c1) & "," & CStr(r2) & "," & CStr(c2)
    countRef = countRef + 1
End Sub

Private Function ExtractColumnAlignments(ByVal tbl As Table, ByVal sampleRow As Long, ByVal colCount As Long) As String
    On Error Resume Next
    If colCount < 1 Then Exit Function
    Dim aligns() As String
    ReDim aligns(0 To colCount - 1)
    Dim i As Long
    For i = 0 To colCount - 1
        aligns(i) = CStr(wdAlignParagraphLeft)
    Next i

    Dim c As Cell
    For Each c In tbl.Range.Cells
        If c.RowIndex = sampleRow Then
            If c.ColumnIndex >= 1 And c.ColumnIndex <= colCount Then
                aligns(c.ColumnIndex - 1) = CStr(SafeAlign(c.Range, wdAlignParagraphLeft))
            End If
        ElseIf c.RowIndex > sampleRow Then
            Exit For
        End If
    Next c

    ExtractColumnAlignments = Join$(aligns, ";")
    On Error GoTo 0
End Function

Private Sub ApplyTableMergeMap(ByVal tbl As Table, ByVal mergeMap As String, ByVal reqCols As Long, ByVal maxRowLimit As Long)
    If Len(Trim$(mergeMap)) = 0 Then Exit Sub
    On Error Resume Next

    Dim totalRows As Long, totalCols As Long
    Err.Clear
    totalRows = tbl.Rows.Count
    If Err.Number <> 0 Or totalRows <= 0 Then
        Err.Clear
        totalRows = GetMaxRowIndex(tbl)
    End If
    totalCols = tbl.Columns.Count
    If reqCols > 0 And totalCols <> reqCols Then
        ' Tetap lanjut selama koordinat merge muat di jumlah kolom target
    End If

    Dim items() As String
    items = Split(mergeMap, ";")
    Dim cnt As Long
    cnt = UBound(items) - LBound(items) + 1

    Dim r1Arr() As Long, c1Arr() As Long, r2Arr() As Long, c2Arr() As Long
    ReDim r1Arr(0 To cnt - 1)
    ReDim c1Arr(0 To cnt - 1)
    ReDim r2Arr(0 To cnt - 1)
    ReDim c2Arr(0 To cnt - 1)

    Dim validCount As Long
    validCount = 0
    Dim i As Long
    For i = LBound(items) To UBound(items)
        Dim p() As String
        p = Split(items(i), ",")
        If UBound(p) = 3 Then
            Dim vr1 As Long, vc1 As Long, vr2 As Long, vc2 As Long
            vr1 = CLng(Val(p(0)))
            vc1 = CLng(Val(p(1)))
            vr2 = CLng(Val(p(2)))
            vc2 = CLng(Val(p(3)))
            If vr1 >= 1 And vc1 >= 1 And vr2 <= totalRows And vc2 <= totalCols Then
                If maxRowLimit <= 0 Or vr2 <= maxRowLimit Then
                    If vr2 > vr1 Or vc2 > vc1 Then
                        r1Arr(validCount) = vr1
                        c1Arr(validCount) = vc1
                        r2Arr(validCount) = vr2
                        c2Arr(validCount) = vc2
                        validCount = validCount + 1
                    End If
                End If
            End If
        End If
    Next i

    If validCount = 0 Then Exit Sub

    ' Sort descending by r1, then c1 so bottom-right merges never shift top-left indices
    Dim j As Long, tmp As Long
    For i = 0 To validCount - 2
        For j = i + 1 To validCount - 1
            If (r1Arr(j) > r1Arr(i)) Or (r1Arr(j) = r1Arr(i) And c1Arr(j) > c1Arr(i)) Then
                tmp = r1Arr(i): r1Arr(i) = r1Arr(j): r1Arr(j) = tmp
                tmp = c1Arr(i): c1Arr(i) = c1Arr(j): c1Arr(j) = tmp
                tmp = r2Arr(i): r2Arr(i) = r2Arr(j): r2Arr(j) = tmp
                tmp = c2Arr(i): c2Arr(i) = c2Arr(j): c2Arr(j) = tmp
            End If
        Next j
    Next i

    For i = 0 To validCount - 1
        Dim cStart As Cell, cEnd As Cell
        Set cStart = Nothing
        Set cEnd = Nothing
        Err.Clear
        Set cStart = tbl.Cell(r1Arr(i), c1Arr(i))
        Set cEnd = tbl.Cell(r2Arr(i), c2Arr(i))
        If Err.Number = 0 And Not cStart Is Nothing And Not cEnd Is Nothing Then
            cStart.Merge cEnd
            ' Trim redundant empty trailing paragraphs created by Word's Merge
            Do While cStart.Range.Paragraphs.Count > 1
                Dim prevPCount As Long
                prevPCount = cStart.Range.Paragraphs.Count
                Dim lastP As Paragraph
                Set lastP = cStart.Range.Paragraphs(prevPCount)
                If Len(Trim$(Replace(Replace(lastP.Range.Text, vbCr, ""), Chr$(7), ""))) = 0 Then
                    If lastP.Range.Start > cStart.Range.Start Then
                        cStart.Range.Document.Range(lastP.Range.Start - 1, lastP.Range.Start).Delete
                    Else
                        Exit Do
                    End If
                    If cStart.Range.Paragraphs.Count >= prevPCount Then Exit Do
                Else
                    Exit Do
                End If
            Loop
        End If
    Next i
    On Error GoTo 0
End Sub

Private Sub ApplyTableGridWidths(ByVal tbl As Table, ByVal gridColsStr As String)
    If Len(Trim$(gridColsStr)) = 0 Then Exit Sub
    On Error Resume Next

    Dim parts() As String
    parts = Split(gridColsStr, ";")
    Dim colCount As Long
    colCount = UBound(parts) - LBound(parts) + 1
    If colCount <= 0 Then Exit Sub

    Dim widths() As Single
    ReDim widths(1 To colCount)
    Dim totalW As Single
    totalW = 0
    Dim i As Long
    For i = 1 To colCount
        widths(i) = CSng(Val(Replace(parts(i - 1), ",", ".")))
        If widths(i) <= 0 Then widths(i) = 72#
        totalW = totalW + widths(i)
    Next i

    tbl.AllowAutoFit = False
    tbl.PreferredWidthType = wdPreferredWidthPoints
    If totalW > 0 Then tbl.PreferredWidth = totalW

    If HasUniformRows(tbl) And tbl.Columns.Count = colCount Then
        For i = 1 To colCount
            tbl.Columns(i).PreferredWidthType = wdPreferredWidthPoints
            tbl.Columns(i).SetWidth widths(i), wdAdjustNone
        Next i
    Else
        ' Safe fallback for merged tables or differing column counts
        Dim c As Cell
        For Each c In tbl.Range.Cells
            If c.ColumnIndex >= 1 And c.ColumnIndex <= colCount Then
                c.PreferredWidthType = wdPreferredWidthPoints
                c.PreferredWidth = widths(c.ColumnIndex)
            End If
        Next c
    End If
    On Error GoTo 0
End Sub

Private Sub ApplyRowHeightsFromPreset(ByVal tbl As Table, ByVal headerHeights As String, _
                                      ByVal bodyHeight As Single, ByVal bodyHeightRule As Long, _
                                      ByVal hdrRowCount As Long)
    On Error Resume Next
    If Not HasUniformRows(tbl) Then Exit Sub
    Dim totalRows As Long
    totalRows = tbl.Rows.Count

    If Len(Trim$(headerHeights)) > 0 Then
        Dim hArr() As String
        hArr = Split(headerHeights, ";")
        Dim i As Long
        For i = 0 To UBound(hArr)
            Dim rIdx As Long
            rIdx = i + 1
            If rIdx > totalRows Or rIdx > hdrRowCount Then Exit For
            Dim hp() As String
            hp = Split(hArr(i), ",")
            If UBound(hp) >= 1 Then
                Dim hVal As Single, hRule As Long
                hVal = CSng(Val(Replace(hp(0), ",", ".")))
                hRule = CLng(Val(hp(1)))
                If hVal > 0 Then
                    tbl.Rows(rIdx).HeightRule = hRule
                    tbl.Rows(rIdx).Height = hVal
                End If
            End If
        Next i
    End If

    If bodyHeight > 0 Then
        Dim bIdx As Long
        For bIdx = hdrRowCount + 1 To totalRows
            tbl.Rows(bIdx).HeightRule = bodyHeightRule
            tbl.Rows(bIdx).Height = bodyHeight
        Next bIdx
    End If
    On Error GoTo 0
End Sub

Private Sub ApplyColumnAlignments(ByVal tbl As Table, ByVal colAlignsStr As String, _
                                  ByVal hdrRowCount As Long, Optional ByVal defaultBodyAlign As Long = -1)
    If Len(Trim$(colAlignsStr)) = 0 Then Exit Sub
    On Error Resume Next
    Dim parts() As String
    parts = Split(colAlignsStr, ";")
    Dim colCount As Long
    colCount = UBound(parts) - LBound(parts) + 1
    If colCount <= 0 Then Exit Sub

    Dim aligns() As Long
    Dim diffCol() As Boolean
    ReDim aligns(1 To colCount)
    ReDim diffCol(1 To colCount)
    Dim anyDiff As Boolean
    anyDiff = False
    Dim i As Long
    For i = 1 To colCount
        aligns(i) = CLng(Val(parts(i - 1)))
        If defaultBodyAlign < 0 Or aligns(i) <> defaultBodyAlign Then
            diffCol(i) = True
            anyDiff = True
        End If
    Next i

    If Not anyDiff Then Exit Sub

    If HasUniformRows(tbl) And tbl.Columns.Count >= colCount Then
        Dim rIdx As Long
        Dim totalRows As Long
        totalRows = tbl.Rows.Count
        For i = 1 To colCount
            If diffCol(i) Then
                For rIdx = hdrRowCount + 1 To totalRows
                    tbl.Cell(rIdx, i).Range.ParagraphFormat.Alignment = aligns(i)
                Next rIdx
            End If
        Next i
    Else
        Dim c As Cell
        For Each c In tbl.Range.Cells
            If c.RowIndex > hdrRowCount Then
                If c.ColumnIndex >= 1 And c.ColumnIndex <= colCount Then
                    If diffCol(c.ColumnIndex) Then
                        If c.Range.ParagraphFormat.Alignment <> aligns(c.ColumnIndex) Then
                            c.Range.ParagraphFormat.Alignment = aligns(c.ColumnIndex)
                        End If
                    End If
                End If
            End If
        Next c
    End If
    On Error GoTo 0
End Sub

Private Sub FormatHeaderRowsMergedSafe(ByVal tbl As Table, ByVal hdrRowCount As Long, _
                                      ByVal bgClr As Long, ByVal fgClr As Long, _
                                      ByVal isBold As Boolean, ByVal isItalic As Boolean, _
                                      ByVal fontName As String, ByVal fontSize As Single, _
                                      ByVal hAlign As Long, ByVal vAlign As Long, _
                                      ByVal spBefore As Single, ByVal spAfter As Single, _
                                      ByVal botBorderStyle As Long, ByVal borderClr As Long, _
                                      ByVal paraBgClr As Long, ByVal fontBgClr As Long, _
                                      ByVal botBorderWidth As Long)
    On Error Resume Next
    Dim c As Cell
    For Each c In tbl.Range.Cells
        If c.RowIndex <= hdrRowCount Then
            With c.Range
                .Shading.BackgroundPatternColor = bgClr
                .ParagraphFormat.Shading.BackgroundPatternColor = paraBgClr
                .Font.Shading.BackgroundPatternColor = fontBgClr
                .Font.Color = fgClr
                .Font.Bold = isBold
                .Font.Italic = isItalic
                If Len(fontName) > 0 Then .Font.Name = fontName
                If fontSize > 0 Then .Font.Size = fontSize
                .ParagraphFormat.Alignment = hAlign
                .ParagraphFormat.SpaceBefore = spBefore
                .ParagraphFormat.SpaceAfter = spAfter
            End With
            If vAlign >= 0 Then c.VerticalAlignment = vAlign
            If c.RowIndex = hdrRowCount Then
                ApplyBorderSafe c.Borders(wdBorderBottom), botBorderStyle, botBorderWidth, borderClr
            End If
        ElseIf c.RowIndex > hdrRowCount Then
            Exit For
        End If
    Next c

    Dim rIdx As Long
    For rIdx = 1 To hdrRowCount
        Err.Clear
        tbl.Rows(rIdx).HeadingFormat = True
    Next rIdx
    On Error GoTo 0
End Sub

' ==============================================================================
' 8. TABLE ENGINEERING TOOLKIT (CLONE, SMART WIDTH, ALIGN, NUMBER, SORT, CLEAN)
' ==============================================================================

' ------------------------------------------------------------------------------
' 8.1 SisipCloneTabelPreset - Sisipkan tabel baru dengan bentuk, lebar, merge & style preset
' ------------------------------------------------------------------------------
Sub SisipCloneTabelPreset()
    If Documents.Count = 0 Then Exit Sub

    Dim activeSlot As String
    activeSlot = GetSettingCached("TableFormat", "ActivePreset", "1")
    If activeSlot = "0" Then activeSlot = "1"

    Dim chosenSlot As String
    If isRepeatExecution Or isSilentExecution Then
        chosenSlot = activeSlot
    Else
        Dim menuTxt As String
        Dim sIdx As Long
        Dim sName As String
        menuTxt = "=== SISIP TABEL BARU DARI PRESET (CLONE BENTUK & STYLE) ===" & vbCrLf & _
                  "Membuat tabel baru lengkap dengan lebar kolom, merge header, warna & border." & vbCrLf & vbCrLf
        For sIdx = 1 To 5
            sName = GetSettingCached("TablePreset" & CStr(sIdx), "Name", "")
            If Len(Trim$(sName)) = 0 Then
                sName = "(Kosong)"
            Else
                sName = sName & " [" & GetSettingCached("TablePreset" & CStr(sIdx), "GridColCount", "?") & " kol x " & _
                        GetSettingCached("TablePreset" & CStr(sIdx), "SourceRowCount", "?") & " brs]"
            End If
            menuTxt = menuTxt & CStr(sIdx) & " = " & sName & vbCrLf
        Next sIdx

        chosenSlot = InputBox(menuTxt & vbCrLf & "Pilih slot preset (1 - 5):", "Sisip Tabel dari Preset", activeSlot)
        If StrPtr(chosenSlot) = 0 Then Exit Sub
        chosenSlot = Trim$(chosenSlot)
        If Len(chosenSlot) = 0 Then chosenSlot = activeSlot
    End If

    If chosenSlot <> "1" And chosenSlot <> "2" And chosenSlot <> "3" And chosenSlot <> "4" And chosenSlot <> "5" Then
        If Not isSilentExecution Then MsgBox "Pilih slot 1 sampai 5!", vbExclamation, "Sisip Tabel dari Preset"
        Exit Sub
    End If

    Dim sectionName As String
    sectionName = "TablePreset" & chosenSlot
    PreloadSettingsSection sectionName
    Dim presetName As String
    presetName = GetSettingCached(sectionName, "Name", "")
    If Len(Trim$(presetName)) = 0 Then
        If Not isSilentExecution Then MsgBox "Slot " & chosenSlot & " masih kosong! Simpan preset tabel terlebih dahulu.", vbExclamation, "Preset Kosong"
        Exit Sub
    End If

    Dim gridColCount As Long, srcRowCount As Long, hdrRowCount As Long
    gridColCount = CLng(Val(GetSettingCached(sectionName, "GridColCount", "3")))
    If gridColCount < 1 Then gridColCount = 3
    srcRowCount = CLng(Val(GetSettingCached(sectionName, "SourceRowCount", "4")))
    If srcRowCount < 2 Then srcRowCount = 4
    hdrRowCount = CLng(Val(GetSettingCached(sectionName, "HeaderRowCount", "1")))
    If hdrRowCount < 1 Then hdrRowCount = 1

    Dim targetRows As Long
    If isRepeatExecution Or isSilentExecution Then
        targetRows = srcRowCount
    Else
        Dim rowInput As String
        rowInput = InputBox( _
            "Preset '" & presetName & "' memiliki " & CStr(gridColCount) & " kolom (" & CStr(hdrRowCount) & " baris header)." & vbCrLf & _
            "Masukkan jumlah total baris yang diinginkan (minimal " & CStr(hdrRowCount + 1) & "):", _
            "Jumlah Baris Tabel Baru", CStr(srcRowCount))
        If StrPtr(rowInput) = 0 Then Exit Sub
        targetRows = CLng(Val(Trim$(rowInput)))
        If targetRows < hdrRowCount Then targetRows = srcRowCount
    End If

    SaveSettingCached "TableFormat", "ActivePreset", chosenSlot
    CatatMacroTerakhir "SisipCloneTabelPreset"

    Dim doc As Document
    Set doc = ActiveDocument
    Dim insRng As Range
    Set insRng = Selection.Range
    insRng.Collapse wdCollapseStart

    Dim ownUndo As Boolean
    Dim fastActive As Boolean
    ownUndo = BeginUndoGroup("Sisip Tabel Clone Preset: " & presetName)
    BeginFastMode True, "Membuat tabel baru dari preset..."
    fastActive = True

    On Error GoTo CleanUpClone
    Dim newTbl As Table
    Set newTbl = doc.Tables.Add(insRng, targetRows, gridColCount)

    Dim cloneMode As String
    If targetRows = srcRowCount Then
        cloneMode = "3"
    Else
        cloneMode = "2"
    End If
    ApplyPresetToTable newTbl, chosenSlot, cloneMode

    Dim firstCell As Cell
    Set firstCell = GetRowFirstCell(newTbl, 1)
    If Not firstCell Is Nothing Then
        Dim selRng As Range
        Set selRng = firstCell.Range
        selRng.Collapse wdCollapseStart
        selRng.Select
    End If

CleanUpClone:
    On Error Resume Next
    If fastActive Then EndFastMode
    EndUndoGroup ownUndo
End Sub

' ------------------------------------------------------------------------------
' 8.2 DistribusiKolomProporsional - Atur lebar kolom pintar pas 100% lebar margin
' ------------------------------------------------------------------------------
Sub DistribusiKolomProporsional()
    Dim tbl As Table
    Set tbl = GetActiveTable("Atur Lebar Kolom Pintar")
    If tbl Is Nothing Then Exit Sub

    Dim defaultMode As String
    defaultMode = GetSettingCached("TableFormat", "LastWidthMode", "1")
    Dim chosenMode As String
    Dim ratioInput As String

    If isRepeatExecution Or isSilentExecution Then
        chosenMode = defaultMode
        ratioInput = GetSettingCached("TableFormat", "LastWidthRatio", "")
    Else
        chosenMode = InputBox( _
            "=== ATUR LEBAR KOLOM PINTAR (100% MARGIN) ===" & vbCrLf & _
            "1 = Proporsional Otomatis (Sesuai panjang isi kolom, pas 100% margin)" & vbCrLf & _
            "2 = Sama Rata 100% Margin (Semua kolom sama lebar)" & vbCrLf & _
            "3 = Rasio / Ukuran Manual (contoh: 1:4:2:2 atau cm: 1.5;6;3;3)" & vbCrLf & vbCrLf & _
            "Masukkan angka (1 - 3):", "Atur Lebar Kolom Pintar", defaultMode)
        If StrPtr(chosenMode) = 0 Then Exit Sub
        chosenMode = Trim$(chosenMode)
        If Len(chosenMode) = 0 Then chosenMode = defaultMode
        If chosenMode <> "1" And chosenMode <> "2" And chosenMode <> "3" Then
            MsgBox "Pilihan tidak valid! Masukkan angka 1, 2, atau 3.", vbExclamation, "Atur Lebar Kolom Pintar"
            Exit Sub
        End If
        SaveSettingCached "TableFormat", "LastWidthMode", chosenMode

        If chosenMode = "3" Then
            Dim defRatio As String
            defRatio = GetSettingCached("TableFormat", "LastWidthRatio", "1:3:2")
            ratioInput = InputBox( _
                "Masukkan rasio kolom (dipisah ':') ATAU lebar cm (dipisah ';'):" & vbCrLf & _
                "- Rasio contoh: 1:4:2:2 (otomatis di-scale ke 100% lebar margin)" & vbCrLf & _
                "- CM contoh: 1.5;6;3;3 (langsung dalam sentimeter)" & vbCrLf & _
                "Jumlah kolom tabel saat ini: " & CStr(tbl.Columns.Count), _
                "Rasio / Lebar Kolom Manual", defRatio)
            If StrPtr(ratioInput) = 0 Then Exit Sub
            ratioInput = Trim$(ratioInput)
            If Len(ratioInput) = 0 Then Exit Sub
            SaveSettingCached "TableFormat", "LastWidthRatio", ratioInput
        End If
    End If

    CatatMacroTerakhir "DistribusiKolomProporsional"

    Dim doc As Document
    Set doc = ActiveDocument
    Dim usableWidth As Single
    usableWidth = doc.PageSetup.PageWidth - doc.PageSetup.LeftMargin - doc.PageSetup.RightMargin
    If usableWidth <= 72 Then usableWidth = CentimetersToPoints(14)

    Dim ownUndo As Boolean
    Dim fastActive As Boolean
    ownUndo = BeginUndoGroup("Atur Lebar Kolom Pintar")
    BeginFastMode True, "Mengatur lebar kolom tabel..."
    fastActive = True

    On Error GoTo CleanUpWidth
    Dim colCount As Long
    colCount = tbl.Columns.Count
    If colCount < 1 Then GoTo CleanUpWidth

    Dim targetWidths() As Single
    ReDim targetWidths(1 To colCount)
    Dim i As Long

    If chosenMode = "2" Then
        Dim equalW As Single
        equalW = usableWidth / colCount
        For i = 1 To colCount
            targetWidths(i) = equalW
        Next i
    ElseIf chosenMode = "3" Then
        If InStr(ratioInput, ";") > 0 Then
            Dim cmParts() As String
            cmParts = Split(ratioInput, ";")
            For i = 1 To colCount
                If (i - 1) <= UBound(cmParts) Then
                    targetWidths(i) = CentimetersToPoints(CSng(Val(Replace(Trim$(cmParts(i - 1)), ",", "."))))
                Else
                    targetWidths(i) = CentimetersToPoints(2)
                End If
                If targetWidths(i) < 18 Then targetWidths(i) = 18
            Next i
        Else
            Dim rParts() As String
            rParts = Split(Replace(ratioInput, ",", ":"), ":")
            Dim rSum As Single
            rSum = 0
            For i = 1 To colCount
                If (i - 1) <= UBound(rParts) Then
                    targetWidths(i) = CSng(Val(Trim$(rParts(i - 1))))
                Else
                    targetWidths(i) = 1
                End If
                If targetWidths(i) <= 0 Then targetWidths(i) = 1
                rSum = rSum + targetWidths(i)
            Next i
            For i = 1 To colCount
                targetWidths(i) = (targetWidths(i) / rSum) * usableWidth
            Next i
        End If
    Else
        ' Mode 1: Smart proportional based on AutoFitContent + scaled cleanly to 100% usableWidth
        tbl.AutoFitBehavior wdAutoFitContent
        Dim curSum As Single
        curSum = 0
        Dim colLengths() As Single
        ReDim colLengths(1 To colCount)

        If HasUniformRows(tbl) Then
            For i = 1 To colCount
                colLengths(i) = tbl.Columns(i).Width
                If colLengths(i) < 18 Then colLengths(i) = 18
                curSum = curSum + colLengths(i)
            Next i
        Else
            Dim maxCharLen() As Long
            ReDim maxCharLen(1 To colCount)
            Dim c As Cell
            For Each c In tbl.Range.Cells
                If c.ColumnIndex >= 1 And c.ColumnIndex <= colCount Then
                    Dim txtLen As Long
                    txtLen = Len(Trim$(Replace(Replace(c.Range.Text, vbCr, ""), Chr$(7), "")))
                    If txtLen > maxCharLen(c.ColumnIndex) Then maxCharLen(c.ColumnIndex) = txtLen
                End If
            Next c
            For i = 1 To colCount
                colLengths(i) = 24# + (maxCharLen(i) * 5.2)
                If colLengths(i) > usableWidth * 0.6 Then colLengths(i) = usableWidth * 0.6
                curSum = curSum + colLengths(i)
            Next i
        End If

        If curSum <= 0 Then curSum = usableWidth
        Dim minColW As Single
        minColW = CentimetersToPoints(1)
        If minColW * colCount > usableWidth Then minColW = usableWidth / colCount * 0.5
        For i = 1 To colCount
            targetWidths(i) = (colLengths(i) / curSum) * usableWidth
            If targetWidths(i) < minColW Then targetWidths(i) = minColW
        Next i
        ' Re-normalize after min-width clamp
        Dim adjSum As Single
        adjSum = 0
        For i = 1 To colCount
            adjSum = adjSum + targetWidths(i)
        Next i
        If adjSum > 0 Then
            For i = 1 To colCount
                targetWidths(i) = (targetWidths(i) / adjSum) * usableWidth
            Next i
        End If
    End If

    tbl.AllowAutoFit = False
    tbl.Rows.Alignment = wdAlignRowCenter
    tbl.PreferredWidthType = wdPreferredWidthPoints
    If HasUniformRows(tbl) Then
        For i = 1 To colCount
            tbl.Columns(i).PreferredWidthType = wdPreferredWidthPoints
            tbl.Columns(i).SetWidth targetWidths(i), wdAdjustNone
        Next i
    Else
        Dim wCell As Cell
        For Each wCell In tbl.Range.Cells
            If wCell.ColumnIndex >= 1 And wCell.ColumnIndex <= colCount Then
                wCell.PreferredWidthType = wdPreferredWidthPoints
                wCell.PreferredWidth = targetWidths(wCell.ColumnIndex)
            End If
        Next wCell
    End If

CleanUpWidth:
    On Error Resume Next
    If fastActive Then EndFastMode
    EndUndoGroup ownUndo
End Sub

' ------------------------------------------------------------------------------
' 8.3 RapikanAlignmentAngkaTabel - Alignment otomatis (Angka Kanan/Tengah, No Tengah, Teks Kiri)
' ------------------------------------------------------------------------------
Sub RapikanAlignmentAngkaTabel()
    Dim tbl As Table
    Set tbl = GetActiveTable("Rapikan Alignment Angka & Teks")
    If tbl Is Nothing Then Exit Sub

    Dim defaultMode As String
    defaultMode = GetSettingCached("TableFormat", "LastNumAlign", "1")
    Dim chosenMode As String

    If isRepeatExecution Or isSilentExecution Then
        chosenMode = defaultMode
    Else
        chosenMode = InputBox( _
            "=== RAPIKAN ALIGNMENT ANGKA & TEKS TABEL ===" & vbCrLf & _
            "Mendeteksi otomatis angka/satuan teknik/persen/mata uang di baris isi:" & vbCrLf & _
            "1 = Angka Rata Kanan, Kolom 'No' Tengah, Teks Rata Kiri (Standar Teknik/Akuntansi)" & vbCrLf & _
            "2 = Angka Rata Tengah, Kolom 'No' Tengah, Teks Rata Kiri" & vbCrLf & vbCrLf & _
            "Masukkan angka (1 - 2):", "Rapikan Alignment Tabel", defaultMode)
        If StrPtr(chosenMode) = 0 Then Exit Sub
        chosenMode = Trim$(chosenMode)
        If Len(chosenMode) = 0 Then chosenMode = defaultMode
        If chosenMode <> "1" And chosenMode <> "2" Then
            MsgBox "Pilihan tidak valid! Masukkan angka 1 atau 2.", vbExclamation, "Rapikan Alignment Tabel"
            Exit Sub
        End If
        SaveSettingCached "TableFormat", "LastNumAlign", chosenMode
    End If

    CatatMacroTerakhir "RapikanAlignmentAngkaTabel"

    Dim numAlign As Long
    numAlign = IIf(chosenMode = "2", wdAlignParagraphCenter, wdAlignParagraphRight)

    Dim ownUndo As Boolean
    Dim fastActive As Boolean
    ownUndo = BeginUndoGroup("Rapikan Alignment Angka & Teks Tabel")
    BeginFastMode True, "Merapikan alignment angka dan teks tabel..."
    fastActive = True

    On Error GoTo CleanUpAlign
    Dim hdrCount As Long
    hdrCount = DetectTableHeaderRowCount(tbl)

    Dim isNoCol As Boolean
    isNoCol = False
    Dim hdrCell1 As Cell
    Set hdrCell1 = GetRowFirstCell(tbl, 1)
    If Not hdrCell1 Is Nothing Then
        Dim h1Txt As String
        h1Txt = LCase$(Trim$(Replace(Replace(hdrCell1.Range.Text, vbCr, ""), Chr$(7), "")))
        If h1Txt = "no" Or h1Txt = "no." Or h1Txt = "#" Then isNoCol = True
    End If

    Dim c As Cell
    Dim updatedCount As Long
    updatedCount = 0
    For Each c In tbl.Range.Cells
        If c.RowIndex > hdrCount Then
            Dim rawTxt As String
            rawTxt = Trim$(Replace(Replace(Replace(c.Range.Text, vbCr, ""), Chr$(7), ""), Chr$(160), " "))
            If Len(rawTxt) > 0 Then
                Dim targetAlign As Long
                If isNoCol And c.ColumnIndex = 1 And IsNumericOrEngineeringValue(rawTxt) Then
                    targetAlign = wdAlignParagraphCenter
                ElseIf IsNumericOrEngineeringValue(rawTxt) Then
                    targetAlign = numAlign
                Else
                    targetAlign = wdAlignParagraphLeft
                End If
                If c.Range.ParagraphFormat.Alignment <> targetAlign Then
                    c.Range.ParagraphFormat.Alignment = targetAlign
                    updatedCount = updatedCount + 1
                End If
            End If
        End If
    Next c

CleanUpAlign:
    On Error Resume Next
    If fastActive Then EndFastMode
    EndUndoGroup ownUndo
End Sub

Private Function IsNumericOrEngineeringValue(ByVal txt As String) As Boolean
    Dim s As String
    s = Trim$(txt)
    If Len(s) = 0 Then Exit Function
    If s = "-" Or s = "—" Or s = "N/A" Then
        IsNumericOrEngineeringValue = True
        Exit Function
    End If

    ' Strip common currency / unit suffixes
    Dim cleaned As String
    cleaned = Replace(s, "Rp", "")
    cleaned = Replace(cleaned, "$", "")
    cleaned = Replace(cleaned, "%", "")
    cleaned = Trim$(cleaned)

    Dim spPos As Long
    spPos = InStr(cleaned, " ")
    If spPos > 1 Then
        Dim leftPart As String
        leftPart = Trim$(Left$(cleaned, spPos - 1))
        If IsNumeric(Replace(Replace(leftPart, ",", "."), " ", "")) Then
            IsNumericOrEngineeringValue = True
            Exit Function
        End If
    End If

    Dim numTest As String
    numTest = Replace(cleaned, ",", ".")
    If IsNumeric(numTest) Then
        IsNumericOrEngineeringValue = True
    End If
End Function

Private Function DetectTableHeaderRowCount(ByVal tbl As Table) As Long
    On Error Resume Next
    Dim hdrCount As Long
    hdrCount = 0
    If HasUniformRows(tbl) Then
        Dim i As Long
        For i = 1 To tbl.Rows.Count
            If tbl.Rows(i).HeadingFormat = -1 Then
                hdrCount = i
            Else
                Exit For
            End If
        Next i
    End If
    If hdrCount < 1 Then hdrCount = 1
    DetectTableHeaderRowCount = hdrCount
    On Error GoTo 0
End Function

' ------------------------------------------------------------------------------
' 8.4 NomorOtomatisKolomTabel - Isi nomor urut 1, 2, 3... otomatis di Kolom 1
' ------------------------------------------------------------------------------
Sub NomorOtomatisKolomTabel()
    Dim tbl As Table
    Set tbl = GetActiveTable("Nomor Urut Otomatis Tabel")
    If tbl Is Nothing Then Exit Sub

    Dim defaultMode As String
    defaultMode = GetSettingCached("TableFormat", "LastAutoNumMode", "2")
    Dim chosenMode As String

    If isRepeatExecution Or isSilentExecution Then
        chosenMode = defaultMode
    Else
        chosenMode = InputBox( _
            "=== NOMOR URUT OTOMATIS KOLOM 1 ===" & vbCrLf & _
            "Mengisi/memperbarui nomor urut 1, 2, 3... di kolom pertama setelah header:" & vbCrLf & _
            "1 = Isi Nomor Urut Saja (1, 2, 3...)" & vbCrLf & _
            "2 = Isi Nomor Urut + Rata Tengah & Lebar Kolom 1 = 1.2 cm" & vbCrLf & vbCrLf & _
            "Masukkan angka (1 - 2):", "Nomor Urut Otomatis Tabel", defaultMode)
        If StrPtr(chosenMode) = 0 Then Exit Sub
        chosenMode = Trim$(chosenMode)
        If Len(chosenMode) = 0 Then chosenMode = defaultMode
        If chosenMode <> "1" And chosenMode <> "2" Then
            MsgBox "Pilihan tidak valid! Masukkan angka 1 atau 2.", vbExclamation, "Nomor Urut Otomatis Tabel"
            Exit Sub
        End If
        SaveSettingCached "TableFormat", "LastAutoNumMode", chosenMode
    End If

    CatatMacroTerakhir "NomorOtomatisKolomTabel"

    Dim ownUndo As Boolean
    Dim fastActive As Boolean
    ownUndo = BeginUndoGroup("Nomor Urut Otomatis Kolom 1")
    BeginFastMode True, "Mengisi nomor urut kolom tabel..."
    fastActive = True

    On Error GoTo CleanUpAutoNum
    Dim hdrCount As Long
    hdrCount = DetectTableHeaderRowCount(tbl)
    Dim totalCols As Long
    totalCols = tbl.Columns.Count

    Dim seqNum As Long
    seqNum = 1
    Dim prevRow As Long
    prevRow = 0

    Dim c As Cell
    For Each c In tbl.Range.Cells
        If c.RowIndex > hdrCount And c.ColumnIndex = 1 And c.RowIndex <> prevRow Then
            prevRow = c.RowIndex
            ' Skip full-width merged sub-header/divider rows
            Dim isFullSpanDivider As Boolean
            isFullSpanDivider = False
            If totalCols > 1 Then
                On Error Resume Next
                Dim nextCell As Cell
                Set nextCell = c.Next
                If Not nextCell Is Nothing Then
                    If nextCell.RowIndex <> c.RowIndex Then isFullSpanDivider = True
                Else
                    isFullSpanDivider = True
                End If
                On Error GoTo CleanUpAutoNum
            End If

            If Not isFullSpanDivider Then
                Dim cellRng As Range
                Set cellRng = c.Range
                cellRng.End = cellRng.End - 1
                cellRng.Text = CStr(seqNum)
                If chosenMode = "2" Then
                    c.Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
                End If
                seqNum = seqNum + 1
            End If
        End If
    Next c

    If chosenMode = "2" And HasUniformRows(tbl) And totalCols >= 1 Then
        tbl.AllowAutoFit = False
        tbl.Columns(1).PreferredWidthType = wdPreferredWidthPoints
        tbl.Columns(1).SetWidth CentimetersToPoints(1.2), wdAdjustNone
    End If

CleanUpAutoNum:
    On Error Resume Next
    If fastActive Then EndFastMode
    EndUndoGroup ownUndo
End Sub

' ------------------------------------------------------------------------------
' 8.5 SortirTabelCepat - Urutkan baris tabel berdasarkan kolom & arah
' ------------------------------------------------------------------------------
Sub SortirTabelCepat()
    Dim tbl As Table
    Set tbl = GetActiveTable("Urutkan Baris Tabel")
    If tbl Is Nothing Then Exit Sub

    If Not HasUniformRows(tbl) Then
        If Not isSilentExecution Then
            MsgBox "Tabel ini memiliki sel yang di-merge secara vertikal sehingga tidak dapat diurutkan otomatis oleh Word.", vbExclamation, "Urutkan Baris Tabel"
        End If
        Exit Sub
    End If

    If tbl.Rows.Count <= 2 Then
        If Not isSilentExecution Then
            MsgBox "Tabel hanya memiliki <= 1 baris data untuk diurutkan.", vbInformation, "Urutkan Baris Tabel"
        End If
        Exit Sub
    End If

    Dim defaultSortSpec As String
    defaultSortSpec = GetSettingCached("TableFormat", "LastSortSpec", "1A")
    Dim sortSpec As String

    If isRepeatExecution Or isSilentExecution Then
        sortSpec = defaultSortSpec
    Else
        Dim colMenu As String
        colMenu = "=== URUTKAN BARIS TABEL CEPAT ===" & vbCrLf & "Daftar kolom:" & vbCrLf
        Dim cIdx As Long
        Dim maxColShow As Long
        maxColShow = tbl.Columns.Count
        If maxColShow > 12 Then maxColShow = 12
        For cIdx = 1 To maxColShow
            Dim hTxt As String
            hTxt = Trim$(Replace(Replace(tbl.Rows(1).Cells(cIdx).Range.Text, vbCr, ""), Chr$(7), ""))
            If Len(hTxt) > 25 Then hTxt = Left$(hTxt, 25) & "..."
            If Len(hTxt) = 0 Then hTxt = "(Kolom " & CStr(cIdx) & ")"
            colMenu = colMenu & "  " & CStr(cIdx) & " = " & hTxt & vbCrLf
        Next cIdx

        sortSpec = InputBox(colMenu & vbCrLf & _
            "Ketik [Nomor Kolom][A/D]:" & vbCrLf & _
            "- A = Ascending (A-Z / Kecil ke Besar), contoh: 1A" & vbCrLf & _
            "- D = Descending (Z-A / Besar ke Kecil), contoh: 2D", _
            "Urutkan Baris Tabel", defaultSortSpec)
        If StrPtr(sortSpec) = 0 Then Exit Sub
        sortSpec = UCase$(Trim$(sortSpec))
        If Len(sortSpec) = 0 Then sortSpec = defaultSortSpec
        SaveSettingCached "TableFormat", "LastSortSpec", sortSpec
    End If

    Dim sortOrder As Long
    sortOrder = wdSortOrderAscending
    If Right$(sortSpec, 1) = "D" Then
        sortOrder = wdSortOrderDescending
        sortSpec = Left$(sortSpec, Len(sortSpec) - 1)
    ElseIf Right$(sortSpec, 1) = "A" Then
        sortOrder = wdSortOrderAscending
        sortSpec = Left$(sortSpec, Len(sortSpec) - 1)
    End If

    Dim targetCol As Long
    targetCol = CLng(Val(sortSpec))
    If targetCol < 1 Or targetCol > tbl.Columns.Count Then
        If Not isSilentExecution Then
            MsgBox "Nomor kolom tidak valid (1 - " & CStr(tbl.Columns.Count) & ").", vbExclamation, "Urutkan Baris Tabel"
        End If
        Exit Sub
    End If

    CatatMacroTerakhir "SortirTabelCepat"

    Dim ownUndo As Boolean
    Dim fastActive As Boolean
    ownUndo = BeginUndoGroup("Urutkan Tabel Kolom " & CStr(targetCol))
    BeginFastMode True, "Mengurutkan baris tabel..."
    fastActive = True

    On Error GoTo CleanUpSort
    ' Auto-detect numeric vs alphanumeric from first non-empty body cell
    Dim sortType As Long
    sortType = wdSortFieldAlphanumeric
    Dim rIdx As Long
    For rIdx = 2 To tbl.Rows.Count
        Dim sampleTxt As String
        sampleTxt = Trim$(Replace(Replace(tbl.Rows(rIdx).Cells(targetCol).Range.Text, vbCr, ""), Chr$(7), ""))
        If Len(sampleTxt) > 0 Then
            If IsNumeric(Replace(sampleTxt, ",", ".")) Then
                sortType = wdSortFieldNumeric
            Else
                sortType = wdSortFieldAlphanumeric
            End If
            Exit For
        End If
    Next rIdx

    tbl.Sort ExcludeHeader:=True, FieldNumber:=targetCol, SortFieldType:=sortType, SortOrder:=sortOrder

CleanUpSort:
    On Error Resume Next
    If fastActive Then EndFastMode
    EndUndoGroup ownUndo
End Sub

' ------------------------------------------------------------------------------
' 8.6 BersihkanDanGabungSelTabel - Utilitas pembersihan baris kosong, padding, spasi, unmerge
' ------------------------------------------------------------------------------
Sub BersihkanDanGabungSelTabel()
    Dim tbl As Table
    Set tbl = GetActiveTable("Bersihkan & Utilitas Tabel")
    If tbl Is Nothing Then Exit Sub

    Dim defaultMode As String
    defaultMode = GetSettingCached("TableFormat", "LastTableCleanMode", "1")
    Dim chosenMode As String

    If isRepeatExecution Or isSilentExecution Then
        chosenMode = defaultMode
    Else
        chosenMode = InputBox( _
            "=== BERSIHKAN & UTILITAS TABEL ===" & vbCrLf & _
            "1 = Hapus Semua Baris Kosong" & vbCrLf & _
            "2 = Padding Rapat (0.06 / 0.10 cm) — Tabel Padat" & vbCrLf & _
            "3 = Padding Normal (0.12 / 0.18 cm) — Standar BJ 41" & vbCrLf & _
            "4 = Padding Lega (0.20 / 0.28 cm) — Presentasi" & vbCrLf & _
            "5 = Bersihkan Spasi & Enter Berlebih di Dalam Sel" & vbCrLf & _
            "6 = Unmerge Sel Terpilih (Pecah Merge ke Grid)" & vbCrLf & vbCrLf & _
            "Masukkan angka (1 - 6):", "Utilitas Tabel", defaultMode)
        If StrPtr(chosenMode) = 0 Then Exit Sub
        chosenMode = Trim$(chosenMode)
        If Len(chosenMode) = 0 Then chosenMode = defaultMode
        If chosenMode <> "1" And chosenMode <> "2" And chosenMode <> "3" And _
           chosenMode <> "4" And chosenMode <> "5" And chosenMode <> "6" Then
            MsgBox "Pilihan tidak valid! Masukkan angka 1 sampai 6.", vbExclamation, "Utilitas Tabel"
            Exit Sub
        End If
        SaveSettingCached "TableFormat", "LastTableCleanMode", chosenMode
    End If

    CatatMacroTerakhir "BersihkanDanGabungSelTabel"

    Dim ownUndo As Boolean
    Dim fastActive As Boolean
    ownUndo = BeginUndoGroup("Utilitas Tabel (Mode " & chosenMode & ")")
    BeginFastMode True, "Menjalankan utilitas tabel..."
    fastActive = True

    On Error GoTo CleanUpUtility
    Select Case chosenMode
        Case "1"
            ' Delete completely empty rows bottom-up
            If HasUniformRows(tbl) Then
                Dim rIdx As Long
                For rIdx = tbl.Rows.Count To 2 Step -1
                    Dim rowEmpty As Boolean
                    rowEmpty = True
                    Dim cItem As Cell
                    For Each cItem In tbl.Rows(rIdx).Cells
                        If Len(Trim$(Replace(Replace(cItem.Range.Text, vbCr, ""), Chr$(7), ""))) > 0 Then
                            rowEmpty = False
                            Exit For
                        End If
                    Next cItem
                    If rowEmpty Then tbl.Rows(rIdx).Delete
                Next rIdx
            End If

        Case "2", "3", "4"
            Dim pV As Single, pH As Single
            If chosenMode = "2" Then
                pV = CentimetersToPoints(0.06): pH = CentimetersToPoints(0.1)
            ElseIf chosenMode = "4" Then
                pV = CentimetersToPoints(0.2): pH = CentimetersToPoints(0.28)
            Else
                pV = CentimetersToPoints(0.12): pH = CentimetersToPoints(0.18)
            End If
            tbl.TopPadding = pV
            tbl.BottomPadding = pV
            tbl.LeftPadding = pH
            tbl.RightPadding = pH
            Dim pCell As Cell
            For Each pCell In tbl.Range.Cells
                If pCell.TopPadding <> pV Then pCell.TopPadding = pV
                If pCell.BottomPadding <> pV Then pCell.BottomPadding = pV
                If pCell.LeftPadding <> pH Then pCell.LeftPadding = pH
                If pCell.RightPadding <> pH Then pCell.RightPadding = pH
            Next pCell

        Case "5"
            ' Clean extra spaces & blank trailing paragraphs inside cells safely
            With tbl.Range.Find
                .ClearFormatting
                .Replacement.ClearFormatting
                .Text = "  "
                .Replacement.Text = " "
                .Forward = True
                .Wrap = wdFindStop
                .MatchWildcards = False
                Do While .Execute(Replace:=wdReplaceAll)
                Loop
            End With

            Dim sCell As Cell
            For Each sCell In tbl.Range.Cells
                Do While sCell.Range.Paragraphs.Count > 1
                    Dim prevCellPCount As Long
                    prevCellPCount = sCell.Range.Paragraphs.Count
                    Dim lp As Paragraph
                    Set lp = sCell.Range.Paragraphs(prevCellPCount)
                    If lp.Range.OMaths.Count = 0 And Len(Trim$(Replace(Replace(lp.Range.Text, vbCr, ""), Chr$(7), ""))) = 0 Then
                        If lp.Range.Start > sCell.Range.Start Then
                            sCell.Range.Document.Range(lp.Range.Start - 1, lp.Range.Start).Delete
                        Else
                            Exit Do
                        End If
                        If sCell.Range.Paragraphs.Count >= prevCellPCount Then Exit Do
                    Else
                        Exit Do
                    End If
                Loop
            Next sCell

        Case "6"
            If Selection.Cells.Count > 0 Then
                Selection.Cells.Split NumRows:=1, NumColumns:=1, MergeBeforeSplit:=False
            End If
    End Select

CleanUpUtility:
    On Error Resume Next
    If fastActive Then EndFastMode
    EndUndoGroup ownUndo
End Sub
