Attribute VB_Name = "modTypography"
Option Explicit

' ==============================================================================
'  ERZYSH TYPOGRAPHY & LAYOUT SUITE
'  Smart list & paragraph indentation, thesis/paper margins (4-4-3-3 cm),
'  line spacing standardization, and engineering unit non-breaking spaces.
' ==============================================================================

' ==============================================================================
' 1. SMART INDENTATION FORMATTER
'    - List Item        -> Left: 1 cm, Right: 0 cm, Special: Hanging By 1 cm
'    - Equation         -> Left: 1 cm, Right: 0 cm, Special: None (0 cm)
'    - Normal Paragraph -> Left: 0 cm, Right: 0 cm, Special: First line By 1 cm
' ==============================================================================
Sub FormatIndentasiPintar()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "FormatIndentasiPintar"

    Dim para As Paragraph
    Dim om As OMath
    Dim indentPt As Single
    Dim cleanTxt As String
    Dim allowTableIndent As Boolean
    Dim selTbl As Table
    indentPt = CentimetersToPoints(1) ' 1 cm

    allowTableIndent = False
    If Not isBatchRepeatExecution Then
        If Selection.Information(wdWithInTable) And Selection.Tables.Count = 1 Then
            Set selTbl = Selection.Tables(1)
            If Selection.Range.Start >= selTbl.Range.Start And Selection.Range.End <= selTbl.Range.End Then
                allowTableIndent = True
            End If
        End If
    End If

    Dim undoRec As UndoRecord
    Dim ownUndo As Boolean
    Set undoRec = Application.UndoRecord
    ownUndo = Not undoRec.IsRecordingCustomRecord
    If ownUndo Then
        undoRec.StartCustomRecord "Format Indentasi Pintar"
    End If

    Application.ScreenUpdating = False
    On Error GoTo CleanUpIndent

    For Each para In Selection.Paragraphs
        If Not allowTableIndent Then
            If para.Range.Information(wdWithInTable) Then GoTo NextPara
        End If

        If isBatchRepeatExecution Then
            If para.OutlineLevel <> wdOutlineLevelBodyText Then GoTo NextPara

            cleanTxt = para.Range.Text
            cleanTxt = Replace(cleanTxt, vbCr, "")
            cleanTxt = Replace(cleanTxt, vbLf, "")
            cleanTxt = Replace(cleanTxt, Chr$(7), "")
            cleanTxt = Replace(cleanTxt, Chr$(11), "")
            cleanTxt = Replace(cleanTxt, Chr$(160), "")
            cleanTxt = Replace(cleanTxt, vbTab, "")
            cleanTxt = Replace(cleanTxt, " ", "")
            If Len(cleanTxt) = 0 Then GoTo NextPara
        End If

        If IsParagraphEquation(para) Then
            ' Set display equations to Left so Word does not keep them centered
            On Error Resume Next
            For Each om In para.Range.OMaths
                If om.Type = wdOMathDisplay Then
                    om.Justification = wdOMathJcLeft
                End If
            Next om
            On Error GoTo CleanUpIndent
        End If

        With para.Format
            ' Reset character-unit indents so centimeter points apply accurately
            .CharacterUnitLeftIndent = 0
            .CharacterUnitRightIndent = 0
            .CharacterUnitFirstLineIndent = 0
            .RightIndent = CentimetersToPoints(0)

            If IsParagraphList(para) Then
                ' Mode List: Left = 1 cm, Right = 0 cm, Special = Hanging By 1 cm
                .TabStops.ClearAll
                .TabStops.Add Position:=indentPt, Alignment:=wdAlignTabLeft, Leader:=wdTabLeaderSpaces
                .LeftIndent = indentPt
                .FirstLineIndent = -indentPt
            ElseIf IsParagraphEquation(para) Then
                ' Mode Equation: Left = 1 cm, Right = 0 cm, Special = (none), Left aligned
                .Alignment = wdAlignParagraphLeft
                .LeftIndent = indentPt
                .FirstLineIndent = CentimetersToPoints(0)
                On Error Resume Next
                .MirrorIndents = False
                On Error GoTo CleanUpIndent
            Else
                ' Mode Paragraf Biasa: Left = 0 cm, Right = 0 cm, Special = First line By 1 cm
                .LeftIndent = CentimetersToPoints(0)
                .FirstLineIndent = indentPt
            End If
        End With
NextPara:
    Next para

CleanUpIndent:
    On Error Resume Next
    Application.ScreenUpdating = True
    If ownUndo And undoRec.IsRecordingCustomRecord Then
        undoRec.EndCustomRecord
    End If
End Sub

Public Function IsParagraphEquation(ByVal para As Paragraph) As Boolean
    If para.Range.OMaths.Count = 0 Then
        IsParagraphEquation = False
        Exit Function
    End If

    If para.Range.OMaths(1).Type = wdOMathDisplay Then
        IsParagraphEquation = True
        Exit Function
    End If

    ' For Inline equations, check if the paragraph contains only equation(s) (plus optional whitespace/punctuation)
    Dim paraClean As String
    paraClean = para.Range.Text
    paraClean = Replace(paraClean, vbCr, "")
    paraClean = Replace(paraClean, vbLf, "")
    paraClean = Replace(paraClean, Chr$(7), "")
    paraClean = Replace(paraClean, Chr$(11), "")
    paraClean = Replace(paraClean, Chr$(160), "")
    paraClean = Replace(paraClean, vbTab, "")
    paraClean = Replace(paraClean, " ", "")

    Dim om As OMath
    Dim omLen As Long
    Dim omClean As String
    omLen = 0
    For Each om In para.Range.OMaths
        omClean = Replace(Replace(Replace(Replace(om.Range.Text, Chr$(11), ""), Chr$(160), ""), vbTab, ""), " ", "")
        omLen = omLen + Len(omClean)
    Next om

    IsParagraphEquation = (Len(paraClean) - omLen <= 2)
End Function

Public Function IsParagraphList(ByVal para As Paragraph) As Boolean
    ' 1. Check if Word recognizes this paragraph as an automatic Bullet / Numbered / Multilevel List
    If para.Range.ListFormat.ListType <> wdListNoNumbering Then
        IsParagraphList = True
        Exit Function
    End If

    ' 2. Fallback: Check if user typed a manual list prefix (e.g., "1. ", "a. ", "1) ", "- ")
    Dim txt As String
    txt = LTrim$(para.Range.Text)
    If Len(txt) = 0 Then
        IsParagraphList = False
        Exit Function
    End If

    ' Manual bullet characters (ChrW(8226), -, *) followed by space or tab
    If Left$(txt, 1) = ChrW(8226) Or Left$(txt, 2) = "- " Or Left$(txt, 2) = "-" & vbTab Or _
       Left$(txt, 2) = "* " Or Left$(txt, 2) = "*" & vbTab Then
        IsParagraphList = True
        Exit Function
    End If

    ' Manual numbering (e.g. "1. ", "10. ", "1.1 ", "1) ", "(1) ") or letter list ("a. ", "a) ")
    Dim i As Long
    Dim ch As String
    Dim hasAlphaNum As Boolean
    Dim hasSeparator As Boolean

    For i = 1 To Len(txt)
        If i > 12 Then Exit For
        ch = Mid$(txt, i, 1)

        If (ch >= "0" And ch <= "9") Then
            hasAlphaNum = True
        ElseIf (i = 1 Or (i = 2 And Left$(txt, 1) = "(")) And ((ch >= "a" And ch <= "z") Or (ch >= "A" And ch <= "Z")) Then
            hasAlphaNum = True
        ElseIf hasAlphaNum And (ch = "." Or ch = ")") Then
            hasSeparator = True
        ElseIf hasAlphaNum And (ch = " " Or ch = vbTab) Then
            If hasSeparator Then
                IsParagraphList = True
            End If
            Exit Function
        ElseIf ch = "(" And i = 1 Then
            ' Skip leading open bracket for (1) or (a)
        Else
            Exit For
        End If
    Next i

    IsParagraphList = False
End Function

' ==============================================================================
' 2. PENGATURAN MARGIN SKRIPSI & KARYA ILMIAH
' ==============================================================================
Sub SetMarginSkripsiStandard()
    ' Standar Skripsi / Tugas Akhir / Laporan Teknik di Indonesia:
    ' Kertas A4, Atas = 4 cm, Kiri = 4 cm, Bawah = 3 cm, Kanan = 3 cm
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "SetMarginSkripsiStandard"

    With ActiveDocument.PageSetup
        .PaperSize = wdPaperA4
        .TopMargin = CentimetersToPoints(4)
        .LeftMargin = CentimetersToPoints(4)
        .BottomMargin = CentimetersToPoints(3)
        .RightMargin = CentimetersToPoints(3)
        .HeaderDistance = CentimetersToPoints(1.5)
        .FooterDistance = CentimetersToPoints(1.5)
    End With

    MsgBox "Margin Skripsi Standard (A4: Kiri 4cm, Atas 4cm, Kanan 3cm, Bawah 3cm) berhasil diterapkan ke seluruh dokumen!", vbInformation, "Margin Skripsi"
End Sub

Sub SetMarginStandard3333()
    ' Standar Internasional: A4, 3 cm di setiap sisi
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "SetMarginStandard3333"

    With ActiveDocument.PageSetup
        .PaperSize = wdPaperA4
        .TopMargin = CentimetersToPoints(3)
        .LeftMargin = CentimetersToPoints(3)
        .BottomMargin = CentimetersToPoints(3)
        .RightMargin = CentimetersToPoints(3)
    End With

    MsgBox "Margin Standard (A4: 3 cm sekeliling) berhasil diterapkan!", vbInformation, "Margin 3-3-3-3"
End Sub

' ==============================================================================
' 3. BERSIHKAN FORMAT KOTOR & STANDARDISASI SPASI 1.5
' ==============================================================================
Sub RapikanSpasiDanFormat()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "RapikanSpasiDanFormat"

    Dim doc As Document
    Set doc = ActiveDocument
    Dim targetRng As Range

    If Selection.Type <> wdSelectionIP And Selection.End > Selection.Start Then
        Set targetRng = Selection.Range
    Else
        Set targetRng = doc.Content
    End If

    Application.ScreenUpdating = False

    ' 1. Terapkan Line Spacing 1.5 lines, Spasi Before & After = 0 pt
    With targetRng.ParagraphFormat
        .LineSpacingRule = wdLineSpace1pt5
        .SpaceBefore = 0
        .SpaceAfter = 0
    End With

    ' 2. Bersihkan spasi ganda (Double Space -> Single Space)
    With targetRng.Find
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

    ' 3. Bersihkan spasi sebelum tanda baca (. , : ; ! ?)
    Dim puncts As Variant, p As Variant
    puncts = Array(".", ",", ":", ";", "!", "?")
    For Each p In puncts
        With targetRng.Find
            .Text = " " & p
            .Replacement.Text = CStr(p)
            .Execute Replace:=wdReplaceAll
        End With
    Next p

    Application.ScreenUpdating = True
    If Not isSilentExecution Then
        MsgBox "Format spasi berhasil dirapikan: Spasi 1.5 diterapkan, spasi ganda dan spasi sebelum tanda baca dibersihkan.", vbInformation, "Rapikan Spasi"
    End If
End Sub

' ==============================================================================
' 4. NON-BREAKING SPACE UNTUK SATUAN TEKNIK (kg, kN, MPa, mm, cm, m, dll)
' ==============================================================================
Sub NonBreakingSpaceSatuanTeknik()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "NonBreakingSpaceSatuanTeknik"

    Dim doc As Document
    Set doc = ActiveDocument
    Dim targetRng As Range

    If Selection.Type <> wdSelectionIP And Selection.End > Selection.Start Then
        Set targetRng = Selection.Range
    Else
        Set targetRng = doc.Content
    End If

    Application.ScreenUpdating = False

    ' Ganti spasi antara angka dan satuan teknik dengan Non-Breaking Space (Chr 160)
    ' agar satuan tidak terputus pindah baris sendiri di ujung kalimat.
    Dim units As Variant, u As Variant
    units = Array("kg", "kN", "N", "MPa", "kPa", "Pa", "mm", "cm", "m", "km", "kg/m3", "ton", "detik", "menit", "jam", ChrW(176) & "C", "%")

    For Each u In units
        With targetRng.Find
            .ClearFormatting
            .Replacement.ClearFormatting
            .MatchWildcards = True
            ' Pola: [0-9] spasi [Satuan]
            .Text = "([0-9]) (" & u & ")([!a-zA-Z0-9])"
            .Replacement.Text = "\1" & Chr$(160) & "\2\3"
            .Forward = True
            .Wrap = wdFindStop
            .Execute Replace:=wdReplaceAll
        End With
    Next u

    Application.ScreenUpdating = True
    If Not isSilentExecution Then
        MsgBox "Non-breaking space berhasil dipasang pada satuan teknik (angka dan satuan tidak akan terputus antar baris).", vbInformation, "Satuan Teknik Rapi"
    End If
End Sub
