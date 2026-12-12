Attribute VB_Name = "modCaptions"
Option Explicit

Private Const LABEL_GBR As String = "Gambar"
Private Const LABEL_TBL As String = "Tabel"
Private Const LABEL_EQ As String = "Persamaan"

' ==============================================================================
' 1. COUNTER BAB OTOMATIS
' ==============================================================================
Sub PasangCounterBab()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "PasangCounterBab"

    Dim doc As Document
    Set doc = ActiveDocument

    Dim findRng As Range, pRng As Range, insRng As Range
    Dim f As Field
    Dim cleanHead As String, nextChar As String
    Dim n As Long, nextPos As Long, lastPos As Long, docEnd As Long
    Dim sudah As Boolean
    Dim errNum As Long, errDesc As String
    Dim ownUndo As Boolean

    ownUndo = BeginUndoGroup("Pasang Counter BAB")
    BeginFastMode True, "Memasang counter BAB otomatis..."
    On Error GoTo CleanUpCounterBab

    Set findRng = doc.Content
    With findRng.Find
        .ClearFormatting
        .Text = "BAB"
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        .MatchCase = False
        .MatchWholeWord = True
        .MatchWildcards = False
        .MatchSoundsLike = False
        .MatchAllWordForms = False
    End With

    lastPos = -1
    Do While findRng.Find.Execute
        Set pRng = findRng.Paragraphs(1).Range

        If Not IsRangeInGeneratedTable(doc, pRng) Then
            cleanHead = Replace$(Left$(pRng.Text, 12), vbTab, " ")
            cleanHead = UCase$(Trim$(Replace$(cleanHead, ChrW$(160), " ")))

            If Left$(cleanHead, 3) = "BAB" Then
                If Len(cleanHead) > 3 Then
                    nextChar = Mid$(cleanHead, 4, 1)
                Else
                    nextChar = ""
                End If

                If Len(cleanHead) = 3 Or nextChar = " " Or nextChar = vbCr Or nextChar = ":" Or nextChar = "-" Then
                    sudah = False
                    If pRng.Fields.Count > 0 Then
                        For Each f In pRng.Fields
                            If f.Type = wdFieldSequence Then
                                If InStr(1, f.Code.Text, "seq bab", vbTextCompare) > 0 Then
                                    sudah = True
                                    Exit For
                                End If
                            End If
                        Next f
                    End If

                    If Not sudah Then
                        Set insRng = pRng.Duplicate
                        insRng.Collapse wdCollapseStart
                        doc.Fields.Add insRng, wdFieldEmpty, "SEQ Bab \h", False
                        n = n + 1
                    End If
                End If
            End If
        End If

        nextPos = pRng.End
        docEnd = doc.Content.End
        If nextPos <= lastPos Or nextPos >= docEnd Then Exit Do
        lastPos = nextPos
        findRng.SetRange nextPos, docEnd
    Loop

    If n > 0 Then
        RefreshMainStoryFieldsFast doc
    End If

CleanUpCounterBab:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0

    If errNum <> 0 Then
        If Not isSilentExecution Then
            MsgBox "Gagal memasang Counter BAB: " & errDesc, vbExclamation, "Counter BAB Erzysh"
        End If
    ElseIf Not isRepeatExecution And Not isSilentExecution Then
        MsgBox n & " Counter BAB berhasil dipasang." & vbCrLf & _
               "(Jika 0, counter sudah pernah dipasang sebelumnya)", vbInformation, "Counter BAB Erzysh"
    End If
End Sub

Private Function IsRangeInGeneratedTable(ByVal doc As Document, ByVal targetRng As Range) As Boolean
    Dim pos As Long
    pos = targetRng.Start

    Dim toc As TableOfContents
    For Each toc In doc.TablesOfContents
        If pos >= toc.Range.Start And pos < toc.Range.End Then
            IsRangeInGeneratedTable = True
            Exit Function
        End If
    Next toc

    Dim tof As TableOfFigures
    For Each tof In doc.TablesOfFigures
        If pos >= tof.Range.Start And pos < tof.Range.End Then
            IsRangeInGeneratedTable = True
            Exit Function
        End If
    Next tof

    Dim idx As Index
    For Each idx In doc.Indexes
        If pos >= idx.Range.Start And pos < idx.Range.End Then
            IsRangeInGeneratedTable = True
            Exit Function
        End If
    Next idx

    Dim toa As TableOfAuthorities
    For Each toa In doc.TablesOfAuthorities
        If pos >= toa.Range.Start And pos < toa.Range.End Then
            IsRangeInGeneratedTable = True
            Exit Function
        End If
    Next toa
End Function

' ==============================================================================
' 2. SISIP CAPTION (QUICK TEXT / NORMAL.DOTM)
' ==============================================================================
Private Function SisipDariQuickText(ByVal entryName As String, Optional ByRef outInsertedRng As Range) As Boolean
    On Error GoTo NotFound
    Dim rng As Range
    Set rng = Selection.Range
    Set outInsertedRng = NormalTemplate.BuildingBlockEntries(entryName).Insert(Where:=rng, RichText:=True)
    SisipDariQuickText = Not (outInsertedRng Is Nothing)
    Exit Function
NotFound:
    Set outInsertedRng = Nothing
    SisipDariQuickText = False
End Function

Private Sub TerapkanStyleJikaAda(ByVal rng As Range, ByVal styleName As String)
    On Error Resume Next
    rng.Style = ActiveDocument.Styles(styleName)
    On Error GoTo 0
End Sub

Private Sub SisipQuickTextDenganDeteksiKanan(ByVal entryName As String, ByVal fallbackLabel As String, ByVal fallbackSeq As String, ByVal fallbackDummy As String, ByVal useBabPrefix As Boolean)
    Dim doc As Document
    Set doc = ActiveDocument

    Dim paraRng As Range
    Set paraRng = Selection.Paragraphs(1).Range

    Dim origRightLen As Long, hasRightText As Boolean
    hasRightText = False
    origRightLen = 0
    If paraRng.End > Selection.End + 1 Then
        Dim rightText As String
        rightText = doc.Range(Selection.End, paraRng.End - 1).Text
        If Len(Trim$(Replace$(Replace$(rightText, ChrW$(160), " "), vbTab, " "))) > 0 Then
            hasRightText = True
            origRightLen = (paraRng.End - 1) - Selection.End
        End If
    End If

    Dim insertedRng As Range
    If SisipDariQuickText(entryName, insertedRng) Then
        Set paraRng = insertedRng.Paragraphs(1).Range

        If StrComp(entryName, "capgraf", vbTextCompare) = 0 Then
            Dim fGraf As Field
            For Each fGraf In insertedRng.Fields
                If fGraf.Type = wdFieldSequence Then
                    If InStr(1, fGraf.Code.Text, "Grafik", vbTextCompare) > 0 And _
                       InStr(1, fGraf.Code.Text, "\r", vbTextCompare) > 0 Then
                        fGraf.Code.Text = Replace$(fGraf.Code.Text, "\r", "\s", , , vbTextCompare)
                    End If
                End If
            Next fGraf
        End If

        Dim fUpd As Field
        For Each fUpd In insertedRng.Fields
            fUpd.Update
        Next fUpd
        insertedRng.Fields.Update

        If hasRightText Then
            Set paraRng = insertedRng.Paragraphs(1).Range
            Dim rightStart As Long
            rightStart = paraRng.End - 1 - origRightLen
            Dim f As Field, lastFld As Field
            For Each f In paraRng.Fields
                If f.Code.End < rightStart Then
                    Set lastFld = f
                End If
            Next f

            If Not lastFld Is Nothing Then
                Dim dummyStart As Long
                dummyStart = lastFld.Result.End + 1
                If dummyStart < rightStart Then
                    Dim dummyRng As Range
                    Set dummyRng = doc.Range(dummyStart, rightStart)
                    Dim rightFirstChar As String
                    rightFirstChar = doc.Range(rightStart, rightStart + 1).Text
                    If rightFirstChar = " " Or rightFirstChar = ChrW$(160) Then
                        dummyRng.Text = ""
                    Else
                        dummyRng.Text = " "
                        dummyRng.Font.Bold = False
                    End If
                End If
            End If
        End If
    Else
        Dim judulText As String
        judulText = IIf(hasRightText, "", fallbackDummy)
        If useBabPrefix Then
            SisipCaptionBab fallbackLabel, fallbackSeq, judulText
        Else
            Dim rng As Range
            Set rng = Selection.Range
            If hasRightText Then
                rng.Text = fallbackLabel & "  "
            Else
                rng.Text = fallbackLabel & "  " & fallbackDummy
            End If
            doc.Fields.Add Range:=doc.Range(rng.Start + Len(fallbackLabel) + 1, rng.Start + Len(fallbackLabel) + 1), Type:=wdFieldEmpty, Text:="SEQ " & fallbackSeq & " \s 1", PreserveFormatting:=False
        End If
        TerapkanStyleJikaAda Selection.Paragraphs(1).Range, entryName
        Selection.Paragraphs(1).Range.Fields.Update
    End If
End Sub

Sub SisipCaptionGambar()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "SisipCaptionGambar"

    Dim errNum As Long, errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Sisip Caption Gambar")
    BeginFastMode False, "Menyisipkan caption gambar..."
    On Error GoTo CleanUpCapGam

    SisipQuickTextDenganDeteksiKanan "capgam", LABEL_GBR, LABEL_GBR, "Caption", True

CleanUpCapGam:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0
    If errNum <> 0 And Not isSilentExecution Then
        MsgBox "Gagal menyisipkan caption gambar: " & errDesc, vbExclamation, "Caption Gambar"
    End If
End Sub

Sub SisipCaptionTabel()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "SisipCaptionTabel"

    Dim errNum As Long, errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Sisip Caption Tabel")
    BeginFastMode False, "Menyisipkan caption tabel..."
    On Error GoTo CleanUpCapTab

    SisipQuickTextDenganDeteksiKanan "captab", LABEL_TBL, LABEL_TBL, "Caption", True

CleanUpCapTab:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0
    If errNum <> 0 And Not isSilentExecution Then
        MsgBox "Gagal menyisipkan caption tabel: " & errDesc, vbExclamation, "Caption Tabel"
    End If
End Sub

Sub SisipCaptionGrafik()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "SisipCaptionGrafik"

    Dim errNum As Long, errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Sisip Caption Grafik")
    BeginFastMode False, "Menyisipkan caption grafik..."
    On Error GoTo CleanUpCapGraf

    SisipQuickTextDenganDeteksiKanan "capgraf", "Grafik", "Grafik", "Grafik", True

CleanUpCapGraf:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0
    If errNum <> 0 And Not isSilentExecution Then
        MsgBox "Gagal menyisipkan caption grafik: " & errDesc, vbExclamation, "Caption Grafik"
    End If
End Sub

Sub SisipCaptionLampiran()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "SisipCaptionLampiran"

    Dim errNum As Long, errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Sisip Caption Lampiran")
    BeginFastMode False, "Menyisipkan caption lampiran..."
    On Error GoTo CleanUpCapLam

    SisipQuickTextDenganDeteksiKanan "caplam", "Lampiran", "Lampiran", "Caption", False

CleanUpCapLam:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0
    If errNum <> 0 And Not isSilentExecution Then
        MsgBox "Gagal menyisipkan caption lampiran: " & errDesc, vbExclamation, "Caption Lampiran"
    End If
End Sub

Sub SisipCaptionPersamaan()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "SisipCaptionPersamaan"

    Dim judul As String
    If isRepeatExecution Then
        judul = ""
    Else
        judul = InputBox("Masukkan nama rumus untuk Daftar Rumus (opsional)." & vbCrLf & _
                         "Biarkan kosong untuk default 'Persamaan (x.y)':", "Caption Rumus (caprum)", "")
        If StrPtr(judul) = 0 Then Exit Sub
        judul = Trim$(judul)
    End If

    Dim errNum As Long, errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Sisip Caption Rumus")
    BeginFastMode False, "Menyisipkan tabel & caption rumus..."
    On Error GoTo CleanUpCapEq

    Dim doc As Document
    Set doc = ActiveDocument

    Dim hasExistingEq As Boolean
    hasExistingEq = False

    Dim insRng As Range
    Set insRng = Selection.Range

    If Not Selection.Information(wdWithInTable) Then
        Dim curParaRng As Range
        Set curParaRng = Selection.Paragraphs(1).Range
        If curParaRng.OMaths.Count > 0 Then
            hasExistingEq = True
            curParaRng.OMaths(1).Range.Copy
            If curParaRng.End > curParaRng.Start Then
                Dim clearRng As Range
                Set clearRng = doc.Range(curParaRng.Start, curParaRng.End - 1)
                clearRng.Text = ""
                Set insRng = clearRng.Duplicate
                insRng.Collapse wdCollapseStart
            End If
        End If
    End If

    Dim tbl As Table
    Set tbl = doc.Tables.Add(Range:=insRng, NumRows:=1, NumColumns:=3)
    tbl.Borders.Enable = False
    tbl.AutoFitBehavior wdAutoFitFixed
    tbl.Rows(1).AllowBreakAcrossPages = False

    Dim usableWidth As Single, sideWidth As Single, midWidth As Single
    usableWidth = doc.PageSetup.PageWidth - doc.PageSetup.LeftMargin - doc.PageSetup.RightMargin
    sideWidth = CentimetersToPoints(1.6)
    midWidth = usableWidth - (2# * sideWidth)
    If midWidth < CentimetersToPoints(3) Then
        sideWidth = usableWidth * 0.15
        midWidth = usableWidth - (2# * sideWidth)
    End If

    tbl.Columns(1).Width = sideWidth
    tbl.Columns(2).Width = midWidth
    tbl.Columns(3).Width = sideWidth

    Dim colIdx As Long
    For colIdx = 1 To 3
        With tbl.Cell(1, colIdx)
            .VerticalAlignment = wdCellAlignVerticalCenter
            With .Range.ParagraphFormat
                .Alignment = wdAlignParagraphCenter
                .SpaceBefore = 0
                .SpaceAfter = 0
                .FirstLineIndent = 0
                .LeftIndent = 0
                .RightIndent = 0
            End With
        End With
    Next colIdx

    Dim eqCell As Cell
    Set eqCell = tbl.Cell(1, 2)
    Dim midRng As Range
    Set midRng = eqCell.Range
    midRng.Collapse wdCollapseStart
    If hasExistingEq Then
        midRng.Paste
        With eqCell.Range.ParagraphFormat
            .Alignment = wdAlignParagraphCenter
            .SpaceBefore = 0
            .SpaceAfter = 0
            .FirstLineIndent = 0
            .LeftIndent = 0
            .RightIndent = 0
        End With
    Else
        Dim newEq As OMath
        Set newEq = doc.OMaths.Add(midRng)
    End If

    Dim numCell As Cell
    Set numCell = tbl.Cell(1, 3)
    TerapkanStyleJikaAda numCell.Range, "caprum"
    numCell.VerticalAlignment = wdCellAlignVerticalCenter
    With numCell.Range.ParagraphFormat
        .Alignment = wdAlignParagraphCenter
        .SpaceBefore = 0
        .SpaceAfter = 0
        .FirstLineIndent = 0
        .LeftIndent = 0
        .RightIndent = 0
    End With

    AppendCellText numCell, LABEL_EQ & " ", True
    AppendCellText numCell, "(", False
    AppendCellField doc, numCell, "SEQ Bab \c"
    AppendCellText numCell, ".", False
    AppendCellField doc, numCell, "SEQ Rumus \s 1"
    AppendCellText numCell, ")", False
    If Len(judul) > 0 Then
        AppendCellText numCell, " " & judul, True
    End If

    numCell.Range.Fields.Update

    If hasExistingEq Then
        Dim afterTbl As Range
        Set afterTbl = tbl.Range.Duplicate
        afterTbl.Collapse wdCollapseEnd
        afterTbl.Select
    Else
        If eqCell.Range.OMaths.Count > 0 Then
            eqCell.Range.OMaths(1).Range.Select
        Else
            eqCell.Range.Select
        End If
    End If

CleanUpCapEq:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0
    If errNum <> 0 And Not isSilentExecution Then
        MsgBox "Gagal menyisipkan caption rumus: " & errDesc, vbExclamation, "Caption Rumus"
    End If
End Sub

Private Sub AppendCellText(ByVal targetCell As Cell, ByVal txt As String, ByVal isHidden As Boolean)
    Dim rng As Range
    Set rng = targetCell.Range
    rng.MoveEnd wdCharacter, -1
    rng.Collapse wdCollapseEnd
    rng.Text = txt
    rng.Font.Hidden = isHidden
    rng.Font.Bold = False
End Sub

Private Sub AppendCellField(ByVal doc As Document, ByVal targetCell As Cell, ByVal fieldCode As String)
    Dim rng As Range
    Set rng = targetCell.Range
    rng.MoveEnd wdCharacter, -1
    rng.Collapse wdCollapseEnd
    Dim fld As Field
    Set fld = doc.Fields.Add(Range:=rng, Type:=wdFieldEmpty, Text:=fieldCode, PreserveFormatting:=False)
    fld.Code.Font.Hidden = False
    fld.Result.Font.Hidden = False
    fld.Result.Font.Bold = False
End Sub

Sub SisipCaptionSumber()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "SisipCaptionSumber"

    Dim errNum As Long, errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Sisip Caption Sumber")
    BeginFastMode False, "Menyisipkan caption sumber..."
    On Error GoTo CleanUpCapSum

    If Not SisipDariQuickText("sumber") Then
        Dim rng As Range
        Set rng = Selection.Range
        rng.Text = "(Sumber: Bina Marga, 2021)"
        TerapkanStyleJikaAda Selection.Paragraphs(1).Range, "sumber"
        rng.Collapse wdCollapseEnd
        rng.Select
    End If

CleanUpCapSum:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0
    If errNum <> 0 And Not isSilentExecution Then
        MsgBox "Gagal menyisipkan caption sumber: " & errDesc, vbExclamation, "Caption Sumber"
    End If
End Sub

Private Sub SisipCaptionBab(ByVal labelName As String, ByVal seqName As String, ByVal judul As String)
    Dim doc As Document
    Set doc = ActiveDocument
    Dim rng As Range
    Set rng = Selection.Range

    rng.ParagraphFormat.Alignment = wdAlignParagraphCenter
    With rng.Font
        .Name = "Times New Roman"
        .Size = 11
        .Bold = True
        .Italic = False
    End With

    rng.Text = labelName & " . " & judul

    Dim dotPos As Long
    dotPos = rng.Start + Len(labelName) + 1

    Dim titleRng As Range
    Set titleRng = doc.Range(dotPos + 2, rng.End)
    titleRng.Font.Bold = False
    titleRng.Font.Italic = False

    doc.Fields.Add Range:=doc.Range(dotPos + 1, dotPos + 1), Type:=wdFieldEmpty, Text:="SEQ " & seqName & " \s 1", PreserveFormatting:=False
    doc.Fields.Add Range:=doc.Range(dotPos, dotPos), Type:=wdFieldEmpty, Text:="SEQ Bab \c", PreserveFormatting:=False

    On Error Resume Next
    titleRng.Select
    On Error GoTo 0
End Sub

' ==============================================================================
' 3. CROSS-REFERENCE CAPTION HELPER
' ==============================================================================
Sub SisipCrossReferenceGambar()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "SisipCrossReferenceGambar"

    Dim refNum As String
    If isRepeatExecution Then
        refNum = "1.1"
    Else
        refNum = InputBox("Masukkan nomor Gambar yang dirujuk (contoh: 2.1 atau 3.4):", "Rujukan Gambar", "1.1")
        If StrPtr(refNum) = 0 Or Len(Trim$(refNum)) = 0 Then Exit Sub
    End If

    Dim errNum As Long, errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Rujukan Gambar")
    BeginFastMode False, "Menyisipkan rujukan gambar..."
    On Error GoTo CleanUpRefGam

    Dim rng As Range
    Set rng = Selection.Range
    rng.Text = "Gambar " & Trim$(refNum)
    rng.Collapse wdCollapseEnd
    rng.Select

CleanUpRefGam:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0
    If errNum <> 0 And Not isSilentExecution Then
        MsgBox "Gagal menyisipkan rujukan gambar: " & errDesc, vbExclamation, "Rujukan Gambar"
    End If
End Sub

Sub SisipCrossReferenceTabel()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "SisipCrossReferenceTabel"

    Dim refNum As String
    If isRepeatExecution Then
        refNum = "1.1"
    Else
        refNum = InputBox("Masukkan nomor Tabel yang dirujuk (contoh: 2.1 atau 4.2):", "Rujukan Tabel", "1.1")
        If StrPtr(refNum) = 0 Or Len(Trim$(refNum)) = 0 Then Exit Sub
    End If

    Dim errNum As Long, errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Rujukan Tabel")
    BeginFastMode False, "Menyisipkan rujukan tabel..."
    On Error GoTo CleanUpRefTab

    Dim rng As Range
    Set rng = Selection.Range
    rng.Text = "Tabel " & Trim$(refNum)
    rng.Collapse wdCollapseEnd
    rng.Select

CleanUpRefTab:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0
    If errNum <> 0 And Not isSilentExecution Then
        MsgBox "Gagal menyisipkan rujukan tabel: " & errDesc, vbExclamation, "Rujukan Tabel"
    End If
End Sub

' ==============================================================================
' 4. REFRESH FIELD & NOMOR DOKUMEN (OPTIMIZED FOR MS WORD 2016)
' ==============================================================================
Sub UpdateSemuaNomorDokumen()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "UpdateSemuaNomorDokumen"
    JalankanUpdateDokumen ActiveDocument, False, "Nomor Diperbarui"
End Sub

Sub UpdateNomorCepat()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "UpdateNomorCepat"
    JalankanUpdateDokumen ActiveDocument, True, "Update Nomor Cepat"
End Sub

Private Sub JalankanUpdateDokumen(ByVal doc As Document, ByVal pageNumbersOnly As Boolean, ByVal dialogTitle As String)
    Dim t0 As Single, elapsed As Single
    t0 = Timer

    Dim errNum As Long, errDesc As String
    Dim lockedFields As Collection
    Dim lockedInlineLinks As Collection
    Dim lockedShapeLinks As Collection
    Set lockedFields = New Collection
    Set lockedInlineLinks = New Collection
    Set lockedShapeLinks = New Collection

    Dim tocCount As Long, tofCount As Long, idxCount As Long, toaCount As Long
    Dim tocWasUnlocked() As Boolean, tofWasUnlocked() As Boolean
    Dim idxWasUnlocked() As Boolean, toaWasUnlocked() As Boolean
    Dim i As Long

    ' Captured AFTER BeginFastMode so CleanUp restores in strict LIFO order
    Dim origScreenUpdating As Boolean
    Dim origPagination As Boolean
    Dim origSpell As Boolean
    Dim origGrammar As Boolean
    Dim origTrackRevisions As Boolean
    Dim origDisplayAlerts As WdAlertLevel
    Dim wnd As Window
    Dim origDocMap As Boolean
    Dim origViewType As WdViewType
    Dim origSeekView As WdSeekView
    Dim switchedView As Boolean
    Dim savedSelRng As Range
    Dim hasSavedSel As Boolean
    Dim envCaptured As Boolean

    BeginFastMode True, "Menyiapkan update nomor & field..."
    On Error GoTo CleanUpUpdateFields

    origScreenUpdating = Application.ScreenUpdating
    origPagination = Application.Options.Pagination
    origSpell = Application.Options.CheckSpellingAsYouType
    origGrammar = Application.Options.CheckGrammarAsYouType
    origTrackRevisions = doc.TrackRevisions
    origDisplayAlerts = Application.DisplayAlerts

    If doc.Windows.Count > 0 Then
        Set wnd = doc.ActiveWindow
        origDocMap = wnd.DocumentMap
        origViewType = wnd.View.Type
        origSeekView = wnd.ActivePane.View.SeekView
    End If
    envCaptured = True

    Application.ScreenUpdating = False
    Application.DisplayAlerts = wdAlertsNone
    Application.Options.Pagination = False
    Application.Options.CheckSpellingAsYouType = False
    Application.Options.CheckGrammarAsYouType = False
    If origTrackRevisions Then doc.TrackRevisions = False

    If Not wnd Is Nothing Then
        If origDocMap Then wnd.DocumentMap = False
        If origViewType <> wdNormalView Then
            If origSeekView = wdSeekMainDocument Then
                If Selection.StoryType = wdMainTextStory Then
                    Set savedSelRng = Selection.Range.Duplicate
                    hasSavedSel = True
                End If
            Else
                wnd.ActivePane.View.SeekView = wdSeekMainDocument
            End If
            On Error Resume Next
            wnd.View.Type = wdNormalView
            switchedView = (wnd.View.Type = wdNormalView)
            On Error GoTo CleanUpUpdateFields
        End If
    End If

    ' Lock entire TOC/TOF/Index/TOA ranges in one native call so nested HYPERLINK/PAGEREF fields are skipped
    tocCount = doc.TablesOfContents.Count
    If tocCount > 0 Then
        ReDim tocWasUnlocked(1 To tocCount)
        For i = 1 To tocCount
            If doc.TablesOfContents(i).Range.Fields.Count > 0 Then
                If Not doc.TablesOfContents(i).Range.Fields(1).Locked Then
                    tocWasUnlocked(i) = True
                    SetRangeFieldsLock doc.TablesOfContents(i).Range, True
                End If
            End If
        Next i
    End If

    tofCount = doc.TablesOfFigures.Count
    If tofCount > 0 Then
        ReDim tofWasUnlocked(1 To tofCount)
        For i = 1 To tofCount
            If doc.TablesOfFigures(i).Range.Fields.Count > 0 Then
                If Not doc.TablesOfFigures(i).Range.Fields(1).Locked Then
                    tofWasUnlocked(i) = True
                    SetRangeFieldsLock doc.TablesOfFigures(i).Range, True
                End If
            End If
        Next i
    End If

    idxCount = doc.Indexes.Count
    If idxCount > 0 Then
        ReDim idxWasUnlocked(1 To idxCount)
        For i = 1 To idxCount
            If doc.Indexes(i).Range.Fields.Count > 0 Then
                If Not doc.Indexes(i).Range.Fields(1).Locked Then
                    idxWasUnlocked(i) = True
                    SetRangeFieldsLock doc.Indexes(i).Range, True
                End If
            End If
        Next i
    End If

    toaCount = doc.TablesOfAuthorities.Count
    If toaCount > 0 Then
        ReDim toaWasUnlocked(1 To toaCount)
        For i = 1 To toaCount
            If doc.TablesOfAuthorities(i).Range.Fields.Count > 0 Then
                If Not doc.TablesOfAuthorities(i).Range.Fields(1).Locked Then
                    toaWasUnlocked(i) = True
                    SetRangeFieldsLock doc.TablesOfAuthorities(i).Range, True
                End If
            End If
        Next i
    End If

    KunciSemuaLinkObjek doc, lockedInlineLinks, lockedShapeLinks

    ' Wake up Word's internal story chain so section 2+ headers/footers are never skipped
    Dim wakeStory As Long
    If doc.Sections.Count > 0 Then
        On Error Resume Next
        wakeStory = doc.Sections(1).Headers(wdHeaderFooterPrimary).Range.StoryType
        On Error GoTo CleanUpUpdateFields
    End If

    UpdateFastStatus "Memperbarui nomor BAB, caption, & field dokumen...", False

    Dim storyRng As Range, curRng As Range
    For Each storyRng In doc.StoryRanges
        Set curRng = storyRng
        Do
            If curRng.Fields.Count > 0 Then
                KunciFieldBeratStory curRng, lockedFields
                curRng.Fields.Update
            End If

            Select Case curRng.StoryType
                Case wdEvenPagesHeaderStory, wdPrimaryHeaderStory, _
                     wdEvenPagesFooterStory, wdPrimaryFooterStory, _
                     wdFirstPageHeaderStory, wdFirstPageFooterStory
                    If curRng.ShapeRange.Count > 0 Then
                        UpdateHeaderFooterShapeFields curRng.ShapeRange, lockedFields
                    End If
            End Select

            Set curRng = curRng.NextStoryRange
        Loop While Not curRng Is Nothing
    Next storyRng

    If tocCount > 0 Then
        UpdateFastStatus "Memperbarui Daftar Isi...", False
        For i = 1 To tocCount
            If tocWasUnlocked(i) Then
                SetRangeFieldsLock doc.TablesOfContents(i).Range, False
                tocWasUnlocked(i) = False
                If pageNumbersOnly Then
                    doc.TablesOfContents(i).UpdatePageNumbers
                Else
                    doc.TablesOfContents(i).Update
                End If
            End If
        Next i
    End If

    If tofCount > 0 Then
        UpdateFastStatus "Memperbarui Daftar Gambar/Tabel/Rumus...", False
        For i = 1 To tofCount
            If tofWasUnlocked(i) Then
                SetRangeFieldsLock doc.TablesOfFigures(i).Range, False
                tofWasUnlocked(i) = False
                If pageNumbersOnly Then
                    doc.TablesOfFigures(i).UpdatePageNumbers
                Else
                    doc.TablesOfFigures(i).Update
                End If
            End If
        Next i
    End If

    If idxCount > 0 Then
        For i = 1 To idxCount
            If idxWasUnlocked(i) Then
                SetRangeFieldsLock doc.Indexes(i).Range, False
                idxWasUnlocked(i) = False
                doc.Indexes(i).Update
            End If
        Next i
    End If

    If toaCount > 0 Then
        For i = 1 To toaCount
            If toaWasUnlocked(i) Then
                SetRangeFieldsLock doc.TablesOfAuthorities(i).Range, False
                toaWasUnlocked(i) = False
                doc.TablesOfAuthorities(i).Update
            End If
        Next i
    End If

CleanUpUpdateFields:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next

    Dim fldItem As Field
    For Each fldItem In lockedFields
        fldItem.Locked = False
    Next fldItem

    Dim ilsItem As InlineShape
    For Each ilsItem In lockedInlineLinks
        ilsItem.LinkFormat.Locked = False
    Next ilsItem

    Dim shpItem As Shape
    For Each shpItem In lockedShapeLinks
        shpItem.LinkFormat.Locked = False
    Next shpItem

    If tocCount > 0 Then
        For i = 1 To tocCount
            If tocWasUnlocked(i) Then SetRangeFieldsLock doc.TablesOfContents(i).Range, False
        Next i
    End If
    If tofCount > 0 Then
        For i = 1 To tofCount
            If tofWasUnlocked(i) Then SetRangeFieldsLock doc.TablesOfFigures(i).Range, False
        Next i
    End If
    If idxCount > 0 Then
        For i = 1 To idxCount
            If idxWasUnlocked(i) Then SetRangeFieldsLock doc.Indexes(i).Range, False
        Next i
    End If
    If toaCount > 0 Then
        For i = 1 To toaCount
            If toaWasUnlocked(i) Then SetRangeFieldsLock doc.TablesOfAuthorities(i).Range, False
        Next i
    End If

    If envCaptured Then
        If origTrackRevisions Then doc.TrackRevisions = True
        Application.Options.CheckSpellingAsYouType = origSpell
        Application.Options.CheckGrammarAsYouType = origGrammar
        Application.Options.Pagination = origPagination
        Application.DisplayAlerts = origDisplayAlerts

        If Not wnd Is Nothing Then
            If switchedView Then
                wnd.View.Type = origViewType
                If origSeekView <> wdSeekMainDocument Then
                    wnd.ActivePane.View.SeekView = origSeekView
                ElseIf hasSavedSel Then
                    savedSelRng.Select
                    wnd.ScrollIntoView savedSelRng, True
                End If
            End If
            If origDocMap Then wnd.DocumentMap = True
        End If

        Application.ScreenUpdating = origScreenUpdating
    End If

    Set lockedFields = Nothing
    Set lockedInlineLinks = Nothing
    Set lockedShapeLinks = Nothing
    Set savedSelRng = Nothing

    EndFastMode
    On Error GoTo 0

    elapsed = Timer - t0
    If elapsed < 0 Then elapsed = elapsed + 86400#

    If errNum <> 0 Then
        If Not isSilentExecution Then
            MsgBox "Gagal memperbarui field dokumen: " & errDesc, vbExclamation, dialogTitle
        End If
    ElseIf Not isRepeatExecution And Not isSilentExecution Then
        If pageNumbersOnly Then
            MsgBox "Nomor BAB, caption, field, & nomor halaman Daftar Isi/Gambar/Tabel berhasil diperbarui!" & vbCrLf & _
                   "(Mode cepat selesai dalam " & Format$(elapsed, "0.00") & " detik)", vbInformation, dialogTitle
        Else
            MsgBox "Semua field, counter BAB, nomor Gambar/Tabel/Rumus, Daftar Isi, dan Daftar Gambar/Tabel berhasil diperbarui!" & vbCrLf & _
                   "(Selesai dalam " & Format$(elapsed, "0.00") & " detik)", vbInformation, dialogTitle
        End If
    End If
End Sub

Private Sub RefreshMainStoryFieldsFast(ByVal doc As Document)
    Dim lockedFields As Collection
    Dim lockedInlineLinks As Collection
    Dim lockedShapeLinks As Collection
    Set lockedFields = New Collection
    Set lockedInlineLinks = New Collection
    Set lockedShapeLinks = New Collection

    Dim tocCount As Long, tofCount As Long, idxCount As Long, toaCount As Long
    Dim tocWasUnlocked() As Boolean, tofWasUnlocked() As Boolean
    Dim idxWasUnlocked() As Boolean, toaWasUnlocked() As Boolean
    Dim i As Long

    On Error GoTo CleanUpMain

    tocCount = doc.TablesOfContents.Count
    If tocCount > 0 Then
        ReDim tocWasUnlocked(1 To tocCount)
        For i = 1 To tocCount
            If doc.TablesOfContents(i).Range.Fields.Count > 0 Then
                If Not doc.TablesOfContents(i).Range.Fields(1).Locked Then
                    tocWasUnlocked(i) = True
                    SetRangeFieldsLock doc.TablesOfContents(i).Range, True
                End If
            End If
        Next i
    End If

    tofCount = doc.TablesOfFigures.Count
    If tofCount > 0 Then
        ReDim tofWasUnlocked(1 To tofCount)
        For i = 1 To tofCount
            If doc.TablesOfFigures(i).Range.Fields.Count > 0 Then
                If Not doc.TablesOfFigures(i).Range.Fields(1).Locked Then
                    tofWasUnlocked(i) = True
                    SetRangeFieldsLock doc.TablesOfFigures(i).Range, True
                End If
            End If
        Next i
    End If

    idxCount = doc.Indexes.Count
    If idxCount > 0 Then
        ReDim idxWasUnlocked(1 To idxCount)
        For i = 1 To idxCount
            If doc.Indexes(i).Range.Fields.Count > 0 Then
                If Not doc.Indexes(i).Range.Fields(1).Locked Then
                    idxWasUnlocked(i) = True
                    SetRangeFieldsLock doc.Indexes(i).Range, True
                End If
            End If
        Next i
    End If

    toaCount = doc.TablesOfAuthorities.Count
    If toaCount > 0 Then
        ReDim toaWasUnlocked(1 To toaCount)
        For i = 1 To toaCount
            If doc.TablesOfAuthorities(i).Range.Fields.Count > 0 Then
                If Not doc.TablesOfAuthorities(i).Range.Fields(1).Locked Then
                    toaWasUnlocked(i) = True
                    SetRangeFieldsLock doc.TablesOfAuthorities(i).Range, True
                End If
            End If
        Next i
    End If

    KunciSemuaLinkObjek doc, lockedInlineLinks, lockedShapeLinks

    Dim mainRng As Range
    Set mainRng = doc.StoryRanges(wdMainTextStory)
    If mainRng.Fields.Count > 0 Then
        KunciFieldBeratStory mainRng, lockedFields
        mainRng.Fields.Update
    End If

CleanUpMain:
    On Error Resume Next
    Dim fldItem As Field
    For Each fldItem In lockedFields
        fldItem.Locked = False
    Next fldItem
    Dim ilsItem As InlineShape
    For Each ilsItem In lockedInlineLinks
        ilsItem.LinkFormat.Locked = False
    Next ilsItem
    Dim shpItem As Shape
    For Each shpItem In lockedShapeLinks
        shpItem.LinkFormat.Locked = False
    Next shpItem
    If tocCount > 0 Then
        For i = 1 To tocCount
            If tocWasUnlocked(i) Then SetRangeFieldsLock doc.TablesOfContents(i).Range, False
        Next i
    End If
    If tofCount > 0 Then
        For i = 1 To tofCount
            If tofWasUnlocked(i) Then SetRangeFieldsLock doc.TablesOfFigures(i).Range, False
        Next i
    End If
    If idxCount > 0 Then
        For i = 1 To idxCount
            If idxWasUnlocked(i) Then SetRangeFieldsLock doc.Indexes(i).Range, False
        Next i
    End If
    If toaCount > 0 Then
        For i = 1 To toaCount
            If toaWasUnlocked(i) Then SetRangeFieldsLock doc.TablesOfAuthorities(i).Range, False
        Next i
    End If
    On Error GoTo 0
End Sub

Private Sub SetRangeFieldsLock(ByVal rng As Range, ByVal lockState As Boolean)
    On Error Resume Next
    rng.Fields.Locked = lockState
    On Error GoTo 0
End Sub

Private Sub KunciFieldBeratStory(ByVal storyRng As Range, ByVal lockedFields As Collection)
    Dim f As Field
    For Each f In storyRng.Fields
        Select Case f.Type
            Case wdFieldTOC, wdFieldTOA, wdFieldIndex, _
                 wdFieldLink, wdFieldEmbed, _
                 wdFieldIncludePicture, wdFieldIncludeText, _
                 wdFieldDDE, wdFieldDDEAuto, _
                 wdFieldRefDoc, wdFieldDatabase, _
                 wdFieldAddin, wdFieldOCX, _
                 wdFieldCitation, wdFieldBibliography
                If Not f.Locked Then
                    f.Locked = True
                    lockedFields.Add f
                End If
        End Select
    Next f
End Sub

Private Sub KunciSemuaLinkObjek(ByVal doc As Document, ByVal lockedInlineLinks As Collection, ByVal lockedShapeLinks As Collection)
    Dim ils As InlineShape
    For Each ils In doc.InlineShapes
        Select Case ils.Type
            Case wdInlineShapeLinkedPicture, _
                 wdInlineShapeLinkedOLEObject, _
                 wdInlineShapeLinkedPictureHorizontalLine, _
                 wdInlineShapeChart
                KunciLinkInlineShape ils, lockedInlineLinks
        End Select
    Next ils

    Dim shp As Shape
    For Each shp In doc.Shapes
        Select Case shp.Type
            Case msoLinkedPicture, msoLinkedOLEObject, msoChart
                KunciLinkShape shp, lockedShapeLinks
        End Select
    Next shp
End Sub

Private Sub KunciLinkInlineShape(ByVal ils As InlineShape, ByVal lockedLinks As Collection)
    On Error GoTo SkipObj
    Dim lf As LinkFormat
    Set lf = ils.LinkFormat
    If lf Is Nothing Then Exit Sub
    If Not lf.Locked Then
        lf.Locked = True
        lockedLinks.Add ils
    End If
SkipObj:
End Sub

Private Sub KunciLinkShape(ByVal shp As Shape, ByVal lockedLinks As Collection)
    On Error GoTo SkipObj
    Dim lf As LinkFormat
    Set lf = shp.LinkFormat
    If lf Is Nothing Then Exit Sub
    If Not lf.Locked Then
        lf.Locked = True
        lockedLinks.Add shp
    End If
SkipObj:
End Sub

Private Sub UpdateHeaderFooterShapeFields(ByVal shpRng As ShapeRange, ByVal lockedFields As Collection)
    Dim shp As Shape
    Dim tfRng As Range
    For Each shp In shpRng
        Select Case shp.Type
            Case msoTextBox, msoAutoShape, msoCallout
                On Error Resume Next
                If shp.TextFrame.HasText Then
                    Set tfRng = shp.TextFrame.TextRange
                    If Err.Number = 0 And Not tfRng Is Nothing Then
                        If tfRng.Fields.Count > 0 Then
                            On Error GoTo 0
                            KunciFieldBeratStory tfRng, lockedFields
                            tfRng.Fields.Update
                        End If
                    End If
                End If
                On Error GoTo 0
        End Select
    Next shp
End Sub
