Attribute VB_Name = "modStyles"
Option Explicit

' ==============================================================================
'  ERZYSH HEADING & DOCUMENT STYLE SUITE
'  Developer : Rilaptra (goodgamerizqi@gmail.com)
'  Provides standard heading styling (Heading 1 BAB, Heading 2 Sub-bab, Heading 3),
'  and document-wide standard style normalization (Times New Roman 12 pt, 1.5 spacing).
' ==============================================================================

Private Const STYLE_TOLERANCE As Single = 0.05

' ==============================================================================
' 1. FORMAT HEADING 1 (BAB)
' ==============================================================================
Sub FormatHeading1Bab()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "FormatHeading1Bab"
    ApplyHeadingFormat "Format Heading 1", "Memformat Heading 1 (BAB)...", _
        wdStyleHeading1, 14, False, wdAlignParagraphCenter, 0, 12, wdLineSpaceSingle, True
End Sub

' ==============================================================================
' 2. FORMAT HEADING 2 (SUB-BAB 1.1)
' ==============================================================================
Sub FormatHeading2SubBab()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "FormatHeading2SubBab"
    ApplyHeadingFormat "Format Heading 2", "Memformat Heading 2 (Sub-bab)...", _
        wdStyleHeading2, 12, False, wdAlignParagraphLeft, 12, 6, wdLineSpace1pt5, False
End Sub

' ==============================================================================
' 3. FORMAT HEADING 3 (SUB-SUB-BAB 1.1.1)
' ==============================================================================
Sub FormatHeading3SubSubBab()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "FormatHeading3SubSubBab"
    ApplyHeadingFormat "Format Heading 3", "Memformat Heading 3 (Sub-sub-bab)...", _
        wdStyleHeading3, 12, True, wdAlignParagraphLeft, 6, 4, wdLineSpace1pt5, False
End Sub

Private Sub ApplyHeadingFormat(ByVal undoLabel As String, ByVal statusMsg As String, _
                               ByVal styleId As WdBuiltinStyle, ByVal fontSize As Single, _
                               ByVal isItalic As Boolean, ByVal align As WdParagraphAlignment, _
                               ByVal spaceBeforePt As Single, ByVal spaceAfterPt As Single, _
                               ByVal lineRule As WdLineSpacing, ByVal clearPageBreakBefore As Boolean)
    Dim doc As Document
    Set doc = ActiveDocument
    Dim targetRng As Range
    Set targetRng = Selection.Range

    Dim targetStyle As Style
    Set targetStyle = doc.Styles(styleId)
    Dim targetStyleName As String
    targetStyleName = targetStyle.NameLocal

    Dim p As Paragraph
    Dim pFont As Font
    Dim pFmt As ParagraphFormat
    Dim curStyle As Style
    Dim errNum As Long
    Dim errDesc As String

    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup(undoLabel)
    BeginFastMode True, statusMsg
    On Error GoTo CleanUpHeading

    For Each p In targetRng.Paragraphs
        Set curStyle = Nothing
        On Error Resume Next
        Set curStyle = p.Style
        On Error GoTo CleanUpHeading
        If curStyle Is Nothing Then
            p.Style = targetStyle
        ElseIf curStyle.NameLocal <> targetStyleName Then
            p.Style = targetStyle
        End If

        Set pFont = p.Range.Font
        With pFont
            If .Name <> "Times New Roman" Then .Name = "Times New Roman"
            If .NameAscii <> "Times New Roman" Then .NameAscii = "Times New Roman"
            If .NameOther <> "Times New Roman" Then .NameOther = "Times New Roman"
            If .NameBi <> "Times New Roman" Then .NameBi = "Times New Roman"
            If Abs(.Size - fontSize) > STYLE_TOLERANCE Then .Size = fontSize
            If .Bold <> True Then .Bold = True
            If .Italic <> isItalic Then .Italic = isItalic
        End With

        Set pFmt = p.Format
        With pFmt
            If .Alignment <> align Then .Alignment = align
            If Abs(.SpaceBefore - spaceBeforePt) > STYLE_TOLERANCE Then .SpaceBefore = spaceBeforePt
            If Abs(.SpaceAfter - spaceAfterPt) > STYLE_TOLERANCE Then .SpaceAfter = spaceAfterPt
            If .LineSpacingRule <> lineRule Then .LineSpacingRule = lineRule
            If Not .KeepWithNext Then .KeepWithNext = True
            If clearPageBreakBefore Then
                If .PageBreakBefore Then .PageBreakBefore = False
            End If
            If Abs(.FirstLineIndent) > STYLE_TOLERANCE Then .FirstLineIndent = 0
            If Abs(.LeftIndent) > STYLE_TOLERANCE Then .LeftIndent = 0
            If Abs(.RightIndent) > STYLE_TOLERANCE Then .RightIndent = 0
        End With
    Next p

CleanUpHeading:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0
    If errNum <> 0 And Not isSilentExecution Then
        MsgBox "Gagal memformat heading: " & errDesc, vbExclamation, "Format Heading"
    End If
End Sub

' ==============================================================================
' 4. STANDARISASI STYLE SELURUH DOKUMEN
' ==============================================================================
Sub StandarisasiSemuaStyleDokumen()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "StandarisasiSemuaStyleDokumen"

    Dim doc As Document
    Set doc = ActiveDocument
    Dim errNum As Long
    Dim errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Standarisasi Style Dokumen")
    BeginFastMode True, "Menstandarisasi semua style dokumen..."
    On Error GoTo CleanUpStdStyles

    On Error Resume Next
    ' 1. Normal Style (Isi Paragraf Standar)
    ApplyStyleSpec doc.Styles(wdStyleNormal), 12, False, False, wdAlignParagraphJustify, 0, 0, wdLineSpace1pt5, False, True

    ' 2. Heading 1 (BAB)
    ApplyStyleSpec doc.Styles(wdStyleHeading1), 14, True, False, wdAlignParagraphCenter, 0, 12, wdLineSpaceSingle, True, False

    ' 3. Heading 2 (Sub-bab)
    ApplyStyleSpec doc.Styles(wdStyleHeading2), 12, True, False, wdAlignParagraphLeft, 12, 6, wdLineSpace1pt5, True, False

    ' 4. Heading 3 (Sub-sub-bab)
    ApplyStyleSpec doc.Styles(wdStyleHeading3), 12, True, True, wdAlignParagraphLeft, 6, 4, wdLineSpace1pt5, True, False

    ' 5. Caption Style
    ApplyStyleSpec doc.Styles(wdStyleCaption), 11, False, False, wdAlignParagraphCenter, 4, 6, wdLineSpaceSingle, False, False

    ' 6. Header & Footer Style
    ApplyHeaderFooterFont doc.Styles(wdStyleHeader), 10
    ApplyHeaderFooterFont doc.Styles(wdStyleFooter), 10

CleanUpStdStyles:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0

    If errNum <> 0 Then
        If Not isSilentExecution Then
            MsgBox "Gagal menstandarisasi style: " & errDesc, vbExclamation, "Standarisasi Style"
        End If
    ElseIf Not isRepeatExecution And Not isSilentExecution Then
        MsgBox "Standarisasi style seluruh dokumen berhasil diterapkan:" & vbCrLf & _
               "- Normal: Times New Roman 12 pt, Justify, Spasi 1.5, 0pt Before/After" & vbCrLf & _
               "- Heading 1 (BAB): TNR 14 pt, Bold, Center, 12pt After, Single Spacing" & vbCrLf & _
               "- Heading 2 (Sub-bab): TNR 12 pt, Bold, Left, 12pt Before, 6pt After" & vbCrLf & _
               "- Heading 3 (Sub-sub-bab): TNR 12 pt, Bold Italic, Left, 6pt Before, 4pt After" & vbCrLf & _
               "- Caption: TNR 11 pt, Center", vbInformation, "Standarisasi Style"
    End If
End Sub

Private Sub ApplyStyleSpec(ByVal st As Style, ByVal fontSize As Single, ByVal isBold As Boolean, _
                           ByVal isItalic As Boolean, ByVal align As WdParagraphAlignment, _
                           ByVal spaceBeforePt As Single, ByVal spaceAfterPt As Single, _
                           ByVal lineRule As WdLineSpacing, ByVal keepNext As Boolean, _
                           ByVal setAllScripts As Boolean)
    With st.Font
        If .Name <> "Times New Roman" Then .Name = "Times New Roman"
        If setAllScripts Then
            If .NameAscii <> "Times New Roman" Then .NameAscii = "Times New Roman"
            If .NameOther <> "Times New Roman" Then .NameOther = "Times New Roman"
            If .NameBi <> "Times New Roman" Then .NameBi = "Times New Roman"
        End If
        If Abs(.Size - fontSize) > STYLE_TOLERANCE Then .Size = fontSize
        If .Bold <> isBold Then .Bold = isBold
        If .Italic <> isItalic Then .Italic = isItalic
    End With
    With st.ParagraphFormat
        If .Alignment <> align Then .Alignment = align
        If .LineSpacingRule <> lineRule Then .LineSpacingRule = lineRule
        If Abs(.SpaceBefore - spaceBeforePt) > STYLE_TOLERANCE Then .SpaceBefore = spaceBeforePt
        If Abs(.SpaceAfter - spaceAfterPt) > STYLE_TOLERANCE Then .SpaceAfter = spaceAfterPt
        If keepNext Then
            If Not .KeepWithNext Then .KeepWithNext = True
        End If
    End With
End Sub

Private Sub ApplyHeaderFooterFont(ByVal st As Style, ByVal fontSize As Single)
    With st.Font
        If .Name <> "Times New Roman" Then .Name = "Times New Roman"
        If Abs(.Size - fontSize) > STYLE_TOLERANCE Then .Size = fontSize
    End With
End Sub
