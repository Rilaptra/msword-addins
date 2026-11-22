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
        MsgBox "Kursor harus berada di dalam tabel!", vbExclamation, "Peringatan Format Tabel"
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
    Set undoRec = Application.UndoRecord
    If Not undoRec.IsRecordingCustomRecord Then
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
    With tbl.Rows(1)
        .HeadingFormat = True
        .Range.Shading.BackgroundPatternColor = RGB(224, 198, 121)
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
    If undoRec.IsRecordingCustomRecord Then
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
        MsgBox "Kursor harus berada di dalam tabel!", vbExclamation, "Format Tabel APA"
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
        .Borders(wdBorderTop).LineWidth = wdLineWidth100
        .Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
        .Borders(wdBorderBottom).LineWidth = wdLineWidth050
    End With

    ' Last Row: Bottom line
    With tbl.Rows(tbl.Rows.Count)
        .Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
        .Borders(wdBorderBottom).LineWidth = wdLineWidth100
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
        MsgBox "Kursor harus berada di dalam tabel!", vbExclamation, "Kunci Baris"
        Exit Sub
    End If

    CatatMacroTerakhir "KunciBarisTabel"

    Dim tbl As Table
    Set tbl = Selection.Tables(1)
    
    On Error Resume Next
    tbl.Rows.AllowBreakAcrossPages = False
    tbl.Rows(1).HeadingFormat = True
    On Error GoTo 0
    
    If Not isRepeatExecution Then
        MsgBox "Baris tabel berhasil dikunci agar tidak terpotong halaman dan judul akan berulang otomatis jika bersambung.", vbInformation, "Tabel Dikunci"
    End If
End Sub

Sub AutoFitTabelLebarHalaman()
    If Not Selection.Information(wdWithInTable) Then
        MsgBox "Kursor harus berada di dalam tabel!", vbExclamation, "AutoFit Tabel"
        Exit Sub
    End If

    CatatMacroTerakhir "AutoFitTabelLebarHalaman"

    Dim tbl As Table
    Set tbl = Selection.Tables(1)
    tbl.AutoFitBehavior wdAutoFitWindow
End Sub

Sub TambahZebraShadingTabel()
    If Not Selection.Information(wdWithInTable) Then
        MsgBox "Kursor harus berada di dalam tabel!", vbExclamation, "Zebra Shading"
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
        MsgBox "Kursor harus berada di dalam tabel!", vbExclamation, "Spasi Tabel 1.5"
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
        MsgBox "Kursor harus berada di dalam tabel!", vbExclamation, "Spasi Tabel 1.0"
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
