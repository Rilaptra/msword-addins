Attribute VB_Name = "modStyles"
Option Explicit

' ==============================================================================
'  ERZYSH HEADING & DOCUMENT STYLE SUITE
'  Developer : Rilaptra (goodgamerizqi@gmail.com)
'  Provides standard heading styling (Heading 1 BAB, Heading 2 Sub-bab, Heading 3),
'  and document-wide standard style normalization (Times New Roman 12 pt, 1.5 spacing).
' ==============================================================================

' ==============================================================================
' 1. FORMAT HEADING 1 (BAB)
' ==============================================================================
Sub FormatHeading1Bab()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "FormatHeading1Bab"

    Dim doc As Document
    Set doc = ActiveDocument
    Dim p As Paragraph
    
    Application.ScreenUpdating = False

    For Each p In Selection.Paragraphs
        p.Style = doc.Styles(wdStyleHeading1)
        With p.Range.Font
            .Name = "Times New Roman"
            .NameAscii = "Times New Roman"
            .NameOther = "Times New Roman"
            .NameBi = "Times New Roman"
            .Size = 14
            .Bold = True
            .Italic = False
        End With
        With p.Format
            .Alignment = wdAlignParagraphCenter
            .SpaceBefore = 0
            .SpaceAfter = 12
            .LineSpacingRule = wdLineSpaceSingle
            .KeepWithNext = True
            .PageBreakBefore = False
            .FirstLineIndent = 0
            .LeftIndent = 0
            .RightIndent = 0
        End With
    Next p

    Application.ScreenUpdating = True
End Sub

' ==============================================================================
' 2. FORMAT HEADING 2 (SUB-BAB 1.1)
' ==============================================================================
Sub FormatHeading2SubBab()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "FormatHeading2SubBab"

    Dim doc As Document
    Set doc = ActiveDocument
    Dim p As Paragraph

    Application.ScreenUpdating = False

    For Each p In Selection.Paragraphs
        p.Style = doc.Styles(wdStyleHeading2)
        With p.Range.Font
            .Name = "Times New Roman"
            .NameAscii = "Times New Roman"
            .NameOther = "Times New Roman"
            .NameBi = "Times New Roman"
            .Size = 12
            .Bold = True
            .Italic = False
        End With
        With p.Format
            .Alignment = wdAlignParagraphLeft
            .SpaceBefore = 12
            .SpaceAfter = 6
            .LineSpacingRule = wdLineSpace1pt5
            .KeepWithNext = True
            .FirstLineIndent = 0
            .LeftIndent = 0
            .RightIndent = 0
        End With
    Next p

    Application.ScreenUpdating = True
End Sub

' ==============================================================================
' 3. FORMAT HEADING 3 (SUB-SUB-BAB 1.1.1)
' ==============================================================================
Sub FormatHeading3SubSubBab()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "FormatHeading3SubSubBab"

    Dim doc As Document
    Set doc = ActiveDocument
    Dim p As Paragraph

    Application.ScreenUpdating = False

    For Each p In Selection.Paragraphs
        p.Style = doc.Styles(wdStyleHeading3)
        With p.Range.Font
            .Name = "Times New Roman"
            .NameAscii = "Times New Roman"
            .NameOther = "Times New Roman"
            .NameBi = "Times New Roman"
            .Size = 12
            .Bold = True
            .Italic = True
        End With
        With p.Format
            .Alignment = wdAlignParagraphLeft
            .SpaceBefore = 6
            .SpaceAfter = 4
            .LineSpacingRule = wdLineSpace1pt5
            .KeepWithNext = True
            .FirstLineIndent = 0
            .LeftIndent = 0
            .RightIndent = 0
        End With
    Next p

    Application.ScreenUpdating = True
End Sub

' ==============================================================================
' 4. STANDARISASI STYLE SELURUH DOKUMEN
' ==============================================================================
Sub StandarisasiSemuaStyleDokumen()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "StandarisasiSemuaStyleDokumen"

    Dim doc As Document
    Set doc = ActiveDocument

    Application.ScreenUpdating = False

    ' 1. Normal Style (Isi Paragraf Standar)
    On Error Resume Next
    With doc.Styles(wdStyleNormal)
        With .Font
            .Name = "Times New Roman"
            .NameAscii = "Times New Roman"
            .NameOther = "Times New Roman"
            .NameBi = "Times New Roman"
            .Size = 12
            .Bold = False
            .Italic = False
        End With
        With .ParagraphFormat
            .Alignment = wdAlignParagraphJustify
            .LineSpacingRule = wdLineSpace1pt5
            .SpaceBefore = 0
            .SpaceAfter = 0
        End With
    End With

    ' 2. Heading 1 (BAB)
    With doc.Styles(wdStyleHeading1)
        With .Font
            .Name = "Times New Roman"
            .Size = 14
            .Bold = True
            .Italic = False
        End With
        With .ParagraphFormat
            .Alignment = wdAlignParagraphCenter
            .SpaceBefore = 0
            .SpaceAfter = 12
            .LineSpacingRule = wdLineSpaceSingle
            .KeepWithNext = True
        End With
    End With

    ' 3. Heading 2 (Sub-bab)
    With doc.Styles(wdStyleHeading2)
        With .Font
            .Name = "Times New Roman"
            .Size = 12
            .Bold = True
            .Italic = False
        End With
        With .ParagraphFormat
            .Alignment = wdAlignParagraphLeft
            .SpaceBefore = 12
            .SpaceAfter = 6
            .LineSpacingRule = wdLineSpace1pt5
            .KeepWithNext = True
        End With
    End With

    ' 4. Heading 3 (Sub-sub-bab)
    With doc.Styles(wdStyleHeading3)
        With .Font
            .Name = "Times New Roman"
            .Size = 12
            .Bold = True
            .Italic = True
        End With
        With .ParagraphFormat
            .Alignment = wdAlignParagraphLeft
            .SpaceBefore = 6
            .SpaceAfter = 4
            .LineSpacingRule = wdLineSpace1pt5
            .KeepWithNext = True
        End With
    End With

    ' 5. Caption Style
    With doc.Styles(wdStyleCaption)
        With .Font
            .Name = "Times New Roman"
            .Size = 11
            .Bold = False
            .Italic = False
        End With
        With .ParagraphFormat
            .Alignment = wdAlignParagraphCenter
            .SpaceBefore = 4
            .SpaceAfter = 6
            .LineSpacingRule = wdLineSpaceSingle
        End With
    End With

    ' 6. Header & Footer Style
    With doc.Styles(wdStyleHeader)
        With .Font
            .Name = "Times New Roman"
            .Size = 10
        End With
    End With
    With doc.Styles(wdStyleFooter)
        With .Font
            .Name = "Times New Roman"
            .Size = 10
        End With
    End With
    On Error GoTo 0

    Application.ScreenUpdating = True

    If Not isRepeatExecution And Not isSilentExecution Then
        MsgBox "Standarisasi style seluruh dokumen berhasil diterapkan:" & vbCrLf & _
               "- Normal: Times New Roman 12 pt, Justify, Spasi 1.5, 0pt Before/After" & vbCrLf & _
               "- Heading 1 (BAB): TNR 14 pt, Bold, Center, 12pt After, Single Spacing" & vbCrLf & _
               "- Heading 2 (Sub-bab): TNR 12 pt, Bold, Left, 12pt Before, 6pt After" & vbCrLf & _
               "- Heading 3 (Sub-sub-bab): TNR 12 pt, Bold Italic, Left, 6pt Before, 4pt After" & vbCrLf & _
               "- Caption: TNR 11 pt, Center", vbInformation, "Standarisasi Style"
    End If
End Sub
