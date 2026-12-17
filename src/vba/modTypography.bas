Attribute VB_Name = "modTypography"
Option Explicit

' ==============================================================================
'  ERZYSH TYPOGRAPHY & LAYOUT SUITE
'  Smart list & paragraph indentation, thesis/paper margins (4-4-3-3 cm),
'  line spacing standardization, and engineering unit non-breaking spaces.
' ==============================================================================

Private Const INDENT_TOLERANCE As Single = 0.05

' ==============================================================================
' 1. SMART INDENTATION FORMATTER
'    - List Item        -> Left: 1 cm (1.25 cm under Heading 4+), Hanging: 1 cm (1.25 cm)
'    - Equation         -> Left: 1 cm (1.25 cm under Heading 4+), Special: None
'    - Normal Paragraph -> Left: 0 cm, Special: First line 1 cm (1.25 cm under Heading 4+)
' ==============================================================================
Sub FormatIndentasiPintar()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "FormatIndentasiPintar"

    Dim para As Paragraph
    Dim pRng As Range
    Dim pFmt As ParagraphFormat
    Dim om As OMath
    Dim indentDefaultPt As Single
    Dim indentH4Pt As Single
    Dim indentPt As Single
    Dim currentHeadingLevel As Long
    Dim pOutline As Long
    Dim allowTableIndent As Boolean
    Dim hasTablesInSel As Boolean
    Dim selTbl As Table
    Dim isEq As Boolean
    Dim isCalcEq As Boolean
    Dim inLegendBlock As Boolean
    Dim legendPrompted As Boolean
    Dim legendCancelled As Boolean
    Dim legendTabPt As Single
    Dim minLegendTabCm As Single
    Dim legendBlockTabReady As Boolean
    Dim prevWasInTable As Boolean
    Dim isAfterTable As Boolean
    Dim needsTabUpdate As Boolean
    Dim processedCount As Long
    Dim errNum As Long
    Dim errDesc As String

    indentDefaultPt = CentimetersToPoints(1) ' 1 cm
    indentH4Pt = CentimetersToPoints(1.25)   ' 1.25 cm (di bawah Heading 4+)
    indentPt = indentDefaultPt
    currentHeadingLevel = GetPrecedingHeadingOutlineLevel(Selection.Paragraphs(1))
    inLegendBlock = IsInLegendBlockAtStart(Selection.Paragraphs(1))
    legendPrompted = False
    legendCancelled = False
    legendTabPt = indentDefaultPt
    minLegendTabCm = 1!
    legendBlockTabReady = False
    prevWasInTable = IsParagraphDirectlyAfterTable(Selection.Paragraphs(1))

    allowTableIndent = False
    hasTablesInSel = (Selection.Range.Tables.Count > 0)
    If Not isBatchRepeatExecution Then
        If Selection.Information(wdWithInTable) And Selection.Tables.Count = 1 Then
            Set selTbl = Selection.Tables(1)
            If Selection.Range.Start >= selTbl.Range.Start And Selection.Range.End <= selTbl.Range.End Then
                allowTableIndent = True
            End If
        End If
    End If

    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Format Indentasi Pintar")
    BeginFastMode True, "Memformat indentasi pintar..."
    On Error GoTo CleanUpIndent

    For Each para In Selection.Paragraphs
        processedCount = processedCount + 1
        If (processedCount Mod 25) = 0 Then
            UpdateFastStatus "Memformat indentasi paragraf ke-" & CStr(processedCount) & "..."
        End If

        Set pRng = para.Range

        If Not allowTableIndent And hasTablesInSel Then
            If pRng.Information(wdWithInTable) Then
                prevWasInTable = True
                GoTo NextPara
            End If
        End If
        isAfterTable = prevWasInTable
        prevWasInTable = False

        pOutline = para.OutlineLevel
        If pOutline >= wdOutlineLevel1 And pOutline <= wdOutlineLevel9 Then
            currentHeadingLevel = pOutline
            inLegendBlock = False
            legendBlockTabReady = False
        End If

        If isBatchRepeatExecution Then
            If pOutline <> wdOutlineLevelBodyText Then GoTo NextPara
            If IsBlankParagraphText(pRng.Text) Then GoTo NextPara
        End If

        If currentHeadingLevel >= wdOutlineLevel4 Then
            indentPt = indentH4Pt
        Else
            indentPt = indentDefaultPt
        End If

        isEq = False
        If pRng.OMaths.Count > 0 Then
            isEq = IsParagraphEquation(para)
        End If

        ' 1. Deteksi header blok keterangan ("Keterangan:", "Dengan:", "Dimana:", "Di mana:")
        If Not isEq And Not IsParagraphList(para) Then
            If IsLegendHeaderParagraph(pRng.Text) Then
                inLegendBlock = True
                legendBlockTabReady = False
                Set pFmt = para.Format
                With pFmt
                    If .CharacterUnitLeftIndent <> 0 Then .CharacterUnitLeftIndent = 0
                    If .CharacterUnitRightIndent <> 0 Then .CharacterUnitRightIndent = 0
                    If .CharacterUnitFirstLineIndent <> 0 Then .CharacterUnitFirstLineIndent = 0
                    If Abs(.RightIndent) > INDENT_TOLERANCE Then .RightIndent = 0
                    If .Alignment <> wdAlignParagraphLeft Then .Alignment = wdAlignParagraphLeft
                    If Abs(.LeftIndent) > INDENT_TOLERANCE Then .LeftIndent = 0
                    If Abs(.FirstLineIndent) > INDENT_TOLERANCE Then .FirstLineIndent = 0
                    If isAfterTable Then
                        If Abs(.SpaceBefore - 5!) > INDENT_TOLERANCE Then .SpaceBefore = 5!
                    End If
                End With
                GoTo NextPara
            End If

            ' 2. Deteksi baris definisi simbol di dalam blok keterangan: [simbol] = [penjelasan]
            If inLegendBlock Then
                If IsLegendDefinitionParagraph(pRng.Text) Then
                    If Not legendPrompted Then
                        legendPrompted = True
                        minLegendTabCm = PromptKeteranganMinTabCm(legendCancelled)
                        If legendCancelled Then GoTo CleanUpIndent
                    End If
                    If Not legendBlockTabReady Then
                        legendTabPt = ComputeAutoLegendTabPt(para, minLegendTabCm)
                        legendBlockTabReady = True
                    End If
                    FormatLegendDefinitionParagraph para, legendTabPt
                    GoTo NextPara
                ElseIf Not IsBlankParagraphText(pRng.Text) Then
                    inLegendBlock = False
                    legendBlockTabReady = False
                End If
            End If
        ElseIf Not IsBlankParagraphText(pRng.Text) Then
            inLegendBlock = False
            legendBlockTabReady = False
        End If

        isCalcEq = False
        If isEq Then
            isCalcEq = IsCalculationEquation(para)
            On Error Resume Next
            For Each om In pRng.OMaths
                If om.Type = wdOMathDisplay Then
                    If isCalcEq Then
                        If om.Justification <> wdOMathJcLeft Then om.Justification = wdOMathJcLeft
                    Else
                        If om.Justification <> wdOMathJcCenter Then om.Justification = wdOMathJcCenter
                    End If
                End If
            Next om
            On Error GoTo CleanUpIndent
        End If

        Set pFmt = para.Format
        With pFmt
            ' Reset character-unit indents only when non-zero
            If .CharacterUnitLeftIndent <> 0 Then .CharacterUnitLeftIndent = 0
            If .CharacterUnitRightIndent <> 0 Then .CharacterUnitRightIndent = 0
            If .CharacterUnitFirstLineIndent <> 0 Then .CharacterUnitFirstLineIndent = 0
            If Abs(.RightIndent) > INDENT_TOLERANCE Then .RightIndent = 0

            If IsParagraphList(para) Then
                ' Mode List: Left = 1 cm (1.25 cm di H4+), Hanging = 1 cm (1.25 cm di H4+)
                needsTabUpdate = True
                If .TabStops.Count = 1 Then
                    If Abs(.TabStops(1).Position - indentPt) <= INDENT_TOLERANCE And _
                       .TabStops(1).Alignment = wdAlignTabLeft Then
                        needsTabUpdate = False
                    End If
                End If
                If needsTabUpdate Then
                    .TabStops.ClearAll
                    .TabStops.Add Position:=indentPt, Alignment:=wdAlignTabLeft, Leader:=wdTabLeaderSpaces
                End If
                If Abs(.LeftIndent - indentPt) > INDENT_TOLERANCE Then .LeftIndent = indentPt
                If Abs(.FirstLineIndent - (-indentPt)) > INDENT_TOLERANCE Then .FirstLineIndent = -indentPt
            ElseIf isEq Then
                If isCalcEq Then
                    ' Mode Perhitungan Multi-Baris / Di Bawah List: Rata Kiri 1 cm (1.25 cm di H4+)
                    If .Alignment <> wdAlignParagraphLeft Then .Alignment = wdAlignParagraphLeft
                    If Abs(.LeftIndent - indentPt) > INDENT_TOLERANCE Then .LeftIndent = indentPt
                    If Abs(.FirstLineIndent) > INDENT_TOLERANCE Then .FirstLineIndent = 0
                Else
                    ' Mode Rumus Tunggal: Rata Tengah (Center)
                    If .Alignment <> wdAlignParagraphCenter Then .Alignment = wdAlignParagraphCenter
                    If Abs(.LeftIndent) > INDENT_TOLERANCE Then .LeftIndent = 0
                    If Abs(.FirstLineIndent) > INDENT_TOLERANCE Then .FirstLineIndent = 0
                End If
                On Error Resume Next
                If .MirrorIndents Then .MirrorIndents = False
                On Error GoTo CleanUpIndent
            Else
                ' Mode Paragraf Biasa: Left = 0 cm, Right = 0 cm, Special = First line 1 cm (1.25 cm di H4+)
                If Abs(.LeftIndent) > INDENT_TOLERANCE Then .LeftIndent = 0
                If Abs(.FirstLineIndent - indentPt) > INDENT_TOLERANCE Then .FirstLineIndent = indentPt
            End If
            If isAfterTable Then
                If Abs(.SpaceBefore - 5!) > INDENT_TOLERANCE Then .SpaceBefore = 5!
            End If
        End With
NextPara:
    Next para

CleanUpIndent:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0
    If errNum <> 0 And Not isSilentExecution Then
        MsgBox "Gagal memformat indentasi: " & errDesc, vbExclamation, "Format Indentasi"
    End If
End Sub

Private Function IsParagraphDirectlyAfterTable(ByVal para As Paragraph) As Boolean
    On Error GoTo NotAfterTable
    If para.Range.Information(wdWithInTable) Then Exit Function
    Dim prevP As Paragraph
    Set prevP = para.Previous
    If prevP Is Nothing Then Exit Function
    IsParagraphDirectlyAfterTable = prevP.Range.Information(wdWithInTable)
    Exit Function
NotAfterTable:
    IsParagraphDirectlyAfterTable = False
End Function

Private Function GetPrecedingHeadingOutlineLevel(ByVal firstPara As Paragraph) As Long
    On Error Resume Next
    Dim curP As Paragraph
    Dim lvl As Long
    Set curP = firstPara.Previous
    Do While Not curP Is Nothing
        lvl = curP.OutlineLevel
        If lvl >= wdOutlineLevel1 And lvl <= wdOutlineLevel9 Then
            GetPrecedingHeadingOutlineLevel = lvl
            Exit Function
        End If
        Set curP = curP.Previous
    Loop
    On Error GoTo 0
End Function

Private Function CleanParaPlainText(ByVal txt As String) As String
    Dim s As String
    s = Replace(txt, vbCr, "")
    s = Replace(s, vbLf, "")
    s = Replace(s, Chr$(7), "")
    s = Replace(s, Chr$(11), " ")
    s = Replace(s, vbTab, " ")
    s = Replace(s, ChrW$(160), " ")
    s = Replace(s, ChrW$(&H200B), "")
    s = Replace(s, ChrW$(&HFEFF), "")
    CleanParaPlainText = Trim$(s)
End Function

Private Function IsLegendHeaderParagraph(ByVal txt As String) As Boolean
    Dim s As String
    s = LCase$(CleanParaPlainText(txt))
    If Right$(s, 1) = ":" Then s = Trim$(Left$(s, Len(s) - 1))
    Select Case s
        Case "keterangan", "dengan", "dimana", "di mana"
            IsLegendHeaderParagraph = True
    End Select
End Function

Private Function IsLegendDefinitionParagraph(ByVal txt As String) As Boolean
    Dim s As String
    s = CleanParaPlainText(txt)
    If Len(s) < 3 Then Exit Function

    Dim eqPos As Long
    eqPos = InStr(1, s, "=", vbBinaryCompare)
    If eqPos <= 1 Or eqPos >= Len(s) Then Exit Function

    Dim leftPart As String
    Dim rightPart As String
    leftPart = Trim$(Replace(Left$(s, eqPos - 1), vbTab, " "))
    rightPart = Trim$(Mid$(s, eqPos + 1))

    If Len(leftPart) = 0 Or Len(leftPart) > 25 Then Exit Function
    If Len(rightPart) = 0 Then Exit Function

    Do While InStr(leftPart, "  ") > 0
        leftPart = Replace(leftPart, "  ", " ")
    Loop

    Dim tokens As Variant
    tokens = Split(leftPart, " ")
    If UBound(tokens) = 0 Then
        If Len(leftPart) > 15 Then Exit Function
    ElseIf UBound(tokens) <= 2 Then
        Dim k As Long
        For k = 0 To UBound(tokens)
            If Len(tokens(k)) > 8 Then Exit Function
        Next k
    Else
        Exit Function
    End If

    IsLegendDefinitionParagraph = True
End Function

Private Function IsInLegendBlockAtStart(ByVal firstPara As Paragraph) As Boolean
    On Error Resume Next
    Dim curP As Paragraph
    Set curP = firstPara.Previous
    Do While Not curP Is Nothing
        If curP.OutlineLevel <> wdOutlineLevelBodyText Then Exit Do
        Dim txt As String
        txt = curP.Range.Text
        If IsBlankParagraphText(txt) Then
            Set curP = curP.Previous
        ElseIf IsLegendHeaderParagraph(txt) Then
            IsInLegendBlockAtStart = True
            Exit Function
        ElseIf IsLegendDefinitionParagraph(txt) Then
            Set curP = curP.Previous
        Else
            Exit Do
        End If
    Loop
    On Error GoTo 0
End Function

Private Function PromptKeteranganMinTabCm(ByRef outCancelled As Boolean) As Single
    outCancelled = False
    Dim defaultCm As String
    defaultCm = GetSettingCached("Typography", "LastKeteranganTabCm", "1")
    Dim chosenCm As String

    If isRepeatExecution Or isSilentExecution Then
        chosenCm = defaultCm
    Else
        chosenCm = InputBox( _
            "Blok 'Keterangan:' terdeteksi!" & vbCrLf & _
            "Masukkan jarak MINIMUM posisi tanda '=' dari kiri (dalam cm):" & vbCrLf & _
            "(Otomatis bertambah +0.5 cm jika ada simbol lebih lebar; Enter untuk default " & defaultCm & " cm)", _
            "Posisi Tab Minimum Keterangan (cm)", defaultCm)
        If StrPtr(chosenCm) = 0 Then
            outCancelled = True
            PromptKeteranganMinTabCm = 1!
            Exit Function
        End If
        chosenCm = Trim$(chosenCm)
        If Len(chosenCm) = 0 Then chosenCm = defaultCm
        SaveSettingCached "Typography", "LastKeteranganTabCm", chosenCm
    End If

    Dim cmVal As Single
    cmVal = CSng(Val(Replace(chosenCm, ",", ".")))
    If cmVal <= 0.2 Or cmVal > 10 Then cmVal = 1#
    PromptKeteranganMinTabCm = cmVal
End Function

Private Function ComputeAutoLegendTabPt(ByVal anchorPara As Paragraph, ByVal minTabCm As Single) As Single
    On Error GoTo FallbackMin
    Dim firstDef As Paragraph
    Set firstDef = anchorPara
    Dim curP As Paragraph
    Set curP = anchorPara.Previous
    Do While Not curP Is Nothing
        If curP.OutlineLevel <> wdOutlineLevelBodyText Then Exit Do
        Dim txt As String
        txt = curP.Range.Text
        If IsBlankParagraphText(txt) Then
            Set curP = curP.Previous
        ElseIf IsLegendDefinitionParagraph(txt) Then
            Set firstDef = curP
            Set curP = curP.Previous
        Else
            Exit Do
        End If
    Loop

    Dim maxWidthPt As Single
    maxWidthPt = 0!
    Set curP = firstDef
    Do While Not curP Is Nothing
        If curP.OutlineLevel <> wdOutlineLevelBodyText Then Exit Do
        Dim fTxt As String
        fTxt = curP.Range.Text
        If IsBlankParagraphText(fTxt) Then
            Set curP = curP.Next
        ElseIf IsLegendDefinitionParagraph(fTxt) Then
            Dim wPt As Single
            wPt = MeasureLegendSymbolWidthPt(curP)
            If wPt > maxWidthPt Then maxWidthPt = wPt
            Set curP = curP.Next
        Else
            Exit Do
        End If
    Loop

    Dim requiredPt As Single
    requiredPt = maxWidthPt + CentimetersToPoints(0.12)
    Dim tabCm As Single
    tabCm = minTabCm
    Do While CentimetersToPoints(tabCm) < requiredPt And tabCm < 10#
        tabCm = tabCm + 0.5!
    Loop
    ComputeAutoLegendTabPt = CentimetersToPoints(tabCm)
    Exit Function

FallbackMin:
    ComputeAutoLegendTabPt = CentimetersToPoints(minTabCm)
End Function

Private Function MeasureLegendSymbolWidthPt(ByVal para As Paragraph) As Single
    On Error GoTo FallbackEst
    Dim s As String
    s = CleanParaPlainText(para.Range.Text)
    Dim eqPos As Long
    eqPos = InStr(1, s, "=", vbBinaryCompare)
    If eqPos <= 1 Then Exit Function

    Dim leftPart As String
    leftPart = Trim$(Replace(Left$(s, eqPos - 1), vbTab, " "))

FallbackEst:
    Dim fontSize As Single
    On Error Resume Next
    fontSize = para.Range.Font.Size
    On Error GoTo 0
    If fontSize <= 0 Or fontSize > 72 Then fontSize = 12!
    MeasureLegendSymbolWidthPt = EstimateSymbolWidthPt(leftPart, fontSize)
End Function

Private Function EstimateSymbolWidthPt(ByVal textStr As String, ByVal fontSize As Single) As Single
    Dim i As Long, ch As String, total As Single
    total = 0!
    For i = 1 To Len(textStr)
        ch = Mid$(textStr, i, 1)
        If ch = " " Then
            total = total + (0.25! * fontSize)
        ElseIf InStr(1, "ilIjtf r.,:;!|()[]/", ch, vbBinaryCompare) > 0 Then
            total = total + (0.28! * fontSize)
        ElseIf InStr(1, "WMmw", ch, vbBinaryCompare) > 0 Then
            total = total + (0.75! * fontSize)
        ElseIf ch >= "A" And ch <= "Z" Then
            total = total + (0.62! * fontSize)
        Else
            total = total + (0.45! * fontSize)
        End If
    Next i
    EstimateSymbolWidthPt = total
End Function

Private Sub FormatLegendDefinitionParagraph(ByVal para As Paragraph, ByVal tabPt As Single)
    On Error Resume Next
    Dim pRng As Range
    Set pRng = para.Range
    If pRng.End > pRng.Start Then pRng.End = pRng.End - 1 ' Exclude trailing paragraph mark

    ' Replace only whitespace around the first '=' with Tab + "= " so subscripts/OMaths stay intact
    Dim findRng As Range
    Set findRng = pRng.Duplicate
    With findRng.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .Text = "="
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = False
        If .Execute Then
            Dim eqStart As Long, eqEnd As Long
            eqStart = findRng.Start
            eqEnd = findRng.End
            Dim docRef As Document
            Set docRef = para.Range.Document

            Do While eqStart > pRng.Start
                Dim prevCh As String
                prevCh = docRef.Range(eqStart - 1, eqStart).Text
                If prevCh = " " Or prevCh = vbTab Or prevCh = Chr$(160) Then
                    eqStart = eqStart - 1
                Else
                    Exit Do
                End If
            Loop

            Do While eqEnd < pRng.End
                Dim nextCh As String
                nextCh = docRef.Range(eqEnd, eqEnd + 1).Text
                If nextCh = " " Or nextCh = vbTab Or nextCh = Chr$(160) Then
                    eqEnd = eqEnd + 1
                Else
                    Exit Do
                End If
            Loop

            Dim eqReplRng As Range
            Set eqReplRng = docRef.Range(eqStart, eqEnd)
            If eqReplRng.Text <> vbTab & "= " Then
                eqReplRng.Text = vbTab & "= "
            End If
        End If
    End With

    Dim hangPt As Single
    hangPt = tabPt + CentimetersToPoints(0.35)

    Dim pFmt As ParagraphFormat
    Set pFmt = para.Format
    With pFmt
        If .CharacterUnitLeftIndent <> 0 Then .CharacterUnitLeftIndent = 0
        If .CharacterUnitRightIndent <> 0 Then .CharacterUnitRightIndent = 0
        If .CharacterUnitFirstLineIndent <> 0 Then .CharacterUnitFirstLineIndent = 0
        If Abs(.RightIndent) > INDENT_TOLERANCE Then .RightIndent = 0
        If .Alignment <> wdAlignParagraphLeft Then .Alignment = wdAlignParagraphLeft

        Dim needsTab As Boolean
        needsTab = True
        If .TabStops.Count = 1 Then
            If Abs(.TabStops(1).Position - tabPt) <= INDENT_TOLERANCE And _
               .TabStops(1).Alignment = wdAlignTabLeft Then
                needsTab = False
            End If
        End If
        If needsTab Then
            .TabStops.ClearAll
            .TabStops.Add Position:=tabPt, Alignment:=wdAlignTabLeft, Leader:=wdTabLeaderSpaces
        End If

        If Abs(.LeftIndent - hangPt) > INDENT_TOLERANCE Then .LeftIndent = hangPt
        If Abs(.FirstLineIndent - (-hangPt)) > INDENT_TOLERANCE Then .FirstLineIndent = -hangPt
    End With
    On Error GoTo 0
End Sub

Private Function GetAdjacentNonBlankParagraph(ByVal para As Paragraph, ByVal direction As Long) As Paragraph
    On Error Resume Next
    Dim curP As Paragraph
    If direction < 0 Then
        Set curP = para.Previous
    Else
        Set curP = para.Next
    End If

    Do While Not curP Is Nothing
        If Not IsBlankParagraphText(curP.Range.Text) Then
            Set GetAdjacentNonBlankParagraph = curP
            Exit Function
        End If
        If direction < 0 Then
            Set curP = curP.Previous
        Else
            Set curP = curP.Next
        End If
    Loop
    On Error GoTo 0
End Function

Private Function IsCalculationEquation(ByVal para As Paragraph) As Boolean
    On Error Resume Next
    Dim om As OMath
    Dim fn As OMathFunction
    For Each om In para.Range.OMaths
        For Each fn In om.Functions
            If fn.Type = wdOMathFunctionEqArray Then
                IsCalculationEquation = True
                On Error GoTo 0
                Exit Function
            End If
        Next fn
    Next om
    On Error GoTo 0

    Dim prevP As Paragraph
    Dim nextP As Paragraph
    Set prevP = GetAdjacentNonBlankParagraph(para, -1)
    Set nextP = GetAdjacentNonBlankParagraph(para, 1)

    If Not prevP Is Nothing Then
        If IsParagraphEquation(prevP) Then
            IsCalculationEquation = True
            Exit Function
        End If
        If IsParagraphList(prevP) Then
            IsCalculationEquation = True
            Exit Function
        End If
    End If

    If Not nextP Is Nothing Then
        If IsParagraphEquation(nextP) Then
            IsCalculationEquation = True
            Exit Function
        End If
    End If
End Function

Private Function IsBlankParagraphText(ByVal txt As String) As Boolean
    Dim i As Long
    Dim code As Long
    For i = 1 To Len(txt)
        code = AscW(Mid$(txt, i, 1))
        Select Case code
            Case 13, 10, 7, 11, 160, 9, 32
                ' Whitespace / paragraph mark / cell mark / line break
            Case Else
                IsBlankParagraphText = False
                Exit Function
        End Select
    Next i
    IsBlankParagraphText = True
End Function

Private Function CountNonWhitespaceChars(ByVal txt As String) As Long
    Dim i As Long
    Dim code As Long
    Dim cnt As Long
    For i = 1 To Len(txt)
        code = AscW(Mid$(txt, i, 1))
        Select Case code
            Case 13, 10, 7, 11, 160, 9, 32
                ' Ignore whitespace
            Case Else
                cnt = cnt + 1
        End Select
    Next i
    CountNonWhitespaceChars = cnt
End Function

Public Function IsParagraphEquation(ByVal para As Paragraph) As Boolean
    Dim pRng As Range
    Set pRng = para.Range

    If pRng.OMaths.Count = 0 Then
        IsParagraphEquation = False
        Exit Function
    End If

    If pRng.OMaths(1).Type = wdOMathDisplay Then
        IsParagraphEquation = True
        Exit Function
    End If

    ' For Inline equations, check if the paragraph contains only equation(s) (plus optional whitespace/punctuation)
    Dim paraLen As Long
    Dim om As OMath
    Dim omLen As Long

    paraLen = CountNonWhitespaceChars(pRng.Text)
    omLen = 0
    For Each om In pRng.OMaths
        omLen = omLen + CountNonWhitespaceChars(om.Range.Text)
    Next om

    IsParagraphEquation = (paraLen - omLen <= 2)
End Function

Public Function IsParagraphList(ByVal para As Paragraph) As Boolean
    Dim pRng As Range
    Set pRng = para.Range

    ' 1. Check if Word recognizes this paragraph as an automatic Bullet / Numbered / Multilevel List
    If pRng.ListFormat.ListType <> wdListNoNumbering Then
        IsParagraphList = True
        Exit Function
    End If

    ' 2. Fallback: Check if user typed a manual list prefix (e.g., "1. ", "a. ", "1) ", "- ")
    Dim txt As String
    txt = LTrim$(Left$(pRng.Text, 16))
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

    Dim errNum As Long
    Dim errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Margin Skripsi Standard")
    BeginFastMode True, "Mengatur margin skripsi standar..."
    On Error GoTo CleanUpMarginSkripsi

    With ActiveDocument.PageSetup
        .PaperSize = wdPaperA4
        .TopMargin = CentimetersToPoints(4)
        .LeftMargin = CentimetersToPoints(4)
        .BottomMargin = CentimetersToPoints(3)
        .RightMargin = CentimetersToPoints(3)
        .HeaderDistance = CentimetersToPoints(1.5)
        .FooterDistance = CentimetersToPoints(1.5)
    End With

CleanUpMarginSkripsi:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0
    If errNum <> 0 Then
        If Not isSilentExecution Then MsgBox "Gagal mengatur margin: " & errDesc, vbExclamation, "Margin Skripsi"
    ElseIf Not isSilentExecution Then
        MsgBox "Margin Skripsi Standard (A4: Kiri 4cm, Atas 4cm, Kanan 3cm, Bawah 3cm) berhasil diterapkan ke seluruh dokumen!", vbInformation, "Margin Skripsi"
    End If
End Sub

Sub SetMarginStandard3333()
    ' Standar Internasional: A4, 3 cm di setiap sisi
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "SetMarginStandard3333"

    Dim errNum As Long
    Dim errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Margin Standard 3-3-3-3")
    BeginFastMode True, "Mengatur margin 3-3-3-3 cm..."
    On Error GoTo CleanUpMargin3333

    With ActiveDocument.PageSetup
        .PaperSize = wdPaperA4
        .TopMargin = CentimetersToPoints(3)
        .LeftMargin = CentimetersToPoints(3)
        .BottomMargin = CentimetersToPoints(3)
        .RightMargin = CentimetersToPoints(3)
    End With

CleanUpMargin3333:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0
    If errNum <> 0 Then
        If Not isSilentExecution Then MsgBox "Gagal mengatur margin: " & errDesc, vbExclamation, "Margin 3-3-3-3"
    ElseIf Not isSilentExecution Then
        MsgBox "Margin Standard (A4: 3 cm sekeliling) berhasil diterapkan!", vbInformation, "Margin 3-3-3-3"
    End If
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

    Dim errNum As Long
    Dim errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Rapikan Spasi & Format")
    BeginFastMode True, "Merapikan spasi & format dokumen..."
    On Error GoTo CleanUpRapikan

    ' 1. Terapkan Line Spacing 1.5 lines, Spasi Before & After = 0 pt
    With targetRng.ParagraphFormat
        .LineSpacingRule = wdLineSpace1pt5
        .SpaceBefore = 0
        .SpaceAfter = 0
    End With

    ' 2. Bersihkan spasi ganda (locale-independent native C++ passes)
    UpdateFastStatus "Membersihkan spasi ganda..."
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
    UpdateFastStatus "Membersihkan spasi sebelum tanda baca..."
    Dim puncts As Variant, p As Variant
    puncts = Array(".", ",", ":", ";", "!", "?")
    With targetRng.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = False
        For Each p In puncts
            .Text = " " & CStr(p)
            .Replacement.Text = CStr(p)
            .Execute Replace:=wdReplaceAll
        Next p
    End With

CleanUpRapikan:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0
    If errNum <> 0 Then
        If Not isSilentExecution Then MsgBox "Gagal merapikan spasi: " & errDesc, vbExclamation, "Rapikan Spasi"
    ElseIf Not isSilentExecution Then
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

    Dim errNum As Long
    Dim errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Non-Breaking Space Satuan")
    BeginFastMode True, "Memasang non-breaking space satuan teknik..."
    On Error GoTo CleanUpNBSP

    ' Ganti spasi antara angka dan satuan teknik dengan Non-Breaking Space (Chr 160)
    ' agar satuan tidak terputus pindah baris sendiri di ujung kalimat.
    Dim units As Variant, u As Variant
    units = Array("kg", "kN", "N", "MPa", "kPa", "Pa", "mm", "cm", "m", "km", "kg/m3", "ton", "detik", "menit", "jam", ChrW(176) & "C", "%")

    With targetRng.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .MatchWildcards = True
        .Forward = True
        .Wrap = wdFindStop
        For Each u In units
            ' Pola: [0-9] spasi [Satuan]
            .Text = "([0-9]) (" & CStr(u) & ")([!a-zA-Z0-9])"
            .Replacement.Text = "\1" & Chr$(160) & "\2\3"
            .Execute Replace:=wdReplaceAll
        Next u
    End With

CleanUpNBSP:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0
    If errNum <> 0 Then
        If Not isSilentExecution Then MsgBox "Gagal memasang non-breaking space: " & errDesc, vbExclamation, "Satuan Teknik Rapi"
    ElseIf Not isSilentExecution Then
        MsgBox "Non-breaking space berhasil dipasang pada satuan teknik (angka dan satuan tidak akan terputus antar baris).", vbInformation, "Satuan Teknik Rapi"
    End If
End Sub
