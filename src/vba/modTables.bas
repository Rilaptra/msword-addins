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
    savedFontSize = GetSetting("ErzyshVBA", "TableFormat", "FontSize", "11")
    savedAlign = GetSetting("ErzyshVBA", "TableFormat", "Alignment", "C")

    Dim tableFontSize As Single
    Dim alignKey As String

    If isRepeatExecution Then
        ' Mode Repeat (Ctrl+Shift+R): Langsung pakai setting terakhir tanpa pop-up!
        tableFontSize = CSng(Val(savedFontSize))
        If tableFontSize <= 0 Or tableFontSize > 100 Then tableFontSize = 11
        alignKey = savedAlign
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
    End If

    ' Catat sebagai macro terakhir yang dijalankan
    CatatMacroTerakhir "FormatTabelTeknik"

    Dim tbl As Table
    Dim r As Long
    Set tbl = Selection.Tables(1)

    Application.ScreenUpdating = False

    On Error Resume Next
    ' 3. Center the table container on page
    tbl.Rows.Alignment = wdAlignRowCenter
    tbl.Rows.AllowBreakAcrossPages = False

    ' 4. Format entire table body
    tbl.Select
    With Selection
        .Shading.BackgroundPatternColor = wdColorAutomatic
        .Font.Size = tableFontSize
        .Borders.Enable = False
        .Cells.VerticalAlignment = wdCellAlignVerticalCenter
        
        ' Cell padding (spacing inside cells for clean engineering presentation)
        .Cells.TopPadding = CentimetersToPoints(0.12)
        .Cells.BottomPadding = CentimetersToPoints(0.12)
        .Cells.LeftPadding = CentimetersToPoints(0.18)
        .Cells.RightPadding = CentimetersToPoints(0.18)

        ' Apply horizontal alignment based on choice
        Select Case alignKey
            Case "J": .ParagraphFormat.Alignment = wdAlignParagraphJustify
            Case "C": .ParagraphFormat.Alignment = wdAlignParagraphCenter
            Case "L": .ParagraphFormat.Alignment = wdAlignParagraphLeft
            ' Case "K": Do not modify current paragraph alignment
        End Select
    End With

    ' 5. Format header row: Brown/Gold shading (BJ 41), bold font, and header always centered
    tbl.Rows(1).Select
    With Selection
        .Shading.BackgroundPatternColor = RGB(224, 198, 121)
        .Font.Bold = True
        .ParagraphFormat.Alignment = wdAlignParagraphCenter
    End With

    ' 6. Apply Header Borders (Single solid lines without .LineWidth)
    With tbl.Rows(1)
        .HeadingFormat = True
        .Borders(wdBorderTop).LineStyle = wdLineStyleSingle
        .Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
    End With

    ' 7. AutoFit content & repaginate for accurate page break detection
    tbl.AutoFitBehavior wdAutoFitContent
    ActiveDocument.Repaginate

    ' 8. Apply bottom border to the row before page split (safe against non-uniform merged rows)
    For r = 1 To tbl.Rows.Count - 1
        If tbl.Rows(r).Range.Information(wdActiveEndPageNumber) <> _
           tbl.Rows(r + 1).Range.Information(wdActiveEndPageNumber) Then
            tbl.Rows(r).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
        End If
    Next r

    ' 9. Apply bottom border to the last row of the table
    tbl.Rows(tbl.Rows.Count).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
    On Error GoTo 0

    ' 10. Restore cursor state
    Selection.Collapse wdCollapseStart

    Application.ScreenUpdating = True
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

    ' Clear all borders & shading
    tbl.Select
    With Selection
        .Borders.Enable = False
        .Shading.BackgroundPatternColor = wdColorAutomatic
        .Cells.VerticalAlignment = wdCellAlignVerticalCenter
        .Cells.TopPadding = CentimetersToPoints(0.12)
        .Cells.BottomPadding = CentimetersToPoints(0.12)
        .Cells.LeftPadding = CentimetersToPoints(0.18)
        .Cells.RightPadding = CentimetersToPoints(0.18)
    End With

    ' Header Row: Top line & Bottom line, Bold
    With tbl.Rows(1)
        .HeadingFormat = True
        .Range.Font.Bold = True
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
    Selection.Collapse wdCollapseStart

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
