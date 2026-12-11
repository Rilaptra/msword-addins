Attribute VB_Name = "modCaptions"
Option Explicit

' ==============================================================================
'  ERZYSH CAPTION & FIELD NUMBERING ENGINE
'  Chapter counter (SEQ Bab), Figure & Table captions with chapter prefix,
'  source attribution, cross-referencing, and document-wide field updating.
' ==============================================================================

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
    Dim p As Paragraph, f As Field, pRng As Range, insRng As Range
    Dim cleanHead As String
    Dim n As Long, sudah As Boolean
    Dim errNum As Long, errDesc As String

    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Pasang Counter BAB")
    BeginFastMode True, "Memasang counter BAB otomatis..."
    On Error GoTo CleanUpCounterBab

    For Each p In doc.Paragraphs
        Set pRng = p.Range
        cleanHead = UCase$(Trim$(Left$(pRng.Text, 12)))
        If Left$(cleanHead, 3) = "BAB" Then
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
    Next p

    doc.Fields.Update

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

' ==============================================================================
' 2. SISIP CAPTION (QUICK TEXT / NORMAL.DOTM: capgam, captab, capgraf, caplam, caprum, sumber)
' ==============================================================================
Private Function SisipDariQuickText(ByVal entryName As String) As Boolean
    On Error GoTo NotFound
    Dim rng As Range
    Set rng = Selection.Range
    NormalTemplate.BuildingBlockEntries(entryName).Insert Where:=rng, RichText:=True
    SisipDariQuickText = True
    Exit Function
NotFound:
    SisipDariQuickText = False
End Function

Private Sub TerapkanStyleJikaAda(ByVal rng As Range, ByVal styleName As String)
    On Error Resume Next
    rng.Style = ActiveDocument.Styles(styleName)
    On Error GoTo 0
End Sub

Sub SisipCaptionGambar()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "SisipCaptionGambar"

    Dim errNum As Long, errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Sisip Caption Gambar")
    BeginFastMode False, "Menyisipkan caption gambar..."
    On Error GoTo CleanUpCapGam

    If Not SisipDariQuickText("capgam") Then
        SisipCaptionBab LABEL_GBR, LABEL_GBR, "Caption"
        TerapkanStyleJikaAda Selection.Paragraphs(1).Range, "capgam"
    End If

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

    If Not SisipDariQuickText("captab") Then
        SisipCaptionBab LABEL_TBL, LABEL_TBL, "Caption"
        TerapkanStyleJikaAda Selection.Paragraphs(1).Range, "captab"
    End If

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

    If Not SisipDariQuickText("capgraf") Then
        SisipCaptionBab "Grafik", "Grafik", "Grafik"
        TerapkanStyleJikaAda Selection.Paragraphs(1).Range, "capgraf"
    End If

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

    If Not SisipDariQuickText("caplam") Then
        Dim doc As Document, rng As Range
        Set doc = ActiveDocument
        Set rng = Selection.Range
        rng.Text = "Lampiran  Caption"
        doc.Fields.Add Range:=doc.Range(rng.Start + 9, rng.Start + 9), Type:=wdFieldEmpty, Text:="SEQ Lampiran \s 1", PreserveFormatting:=False
        TerapkanStyleJikaAda Selection.Paragraphs(1).Range, "caplam"
    End If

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

    ' Cell 2: Equation
    Dim midRng As Range
    Set midRng = tbl.Cell(1, 2).Range
    midRng.Collapse wdCollapseStart
    If hasExistingEq Then
        midRng.Paste
        With tbl.Cell(1, 2).Range.ParagraphFormat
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

    ' Cell 3: Caption number (Bab.No) with style 'caprum' & hidden Daftar Rumus text
    Dim numCellRng As Range
    Set numCellRng = tbl.Cell(1, 3).Range
    TerapkanStyleJikaAda numCellRng, "caprum"
    tbl.Cell(1, 3).VerticalAlignment = wdCellAlignVerticalCenter
    With tbl.Cell(1, 3).Range.ParagraphFormat
        .Alignment = wdAlignParagraphCenter
        .SpaceBefore = 0
        .SpaceAfter = 0
        .FirstLineIndent = 0
        .LeftIndent = 0
        .RightIndent = 0
    End With

    Dim pRng As Range
    Set pRng = tbl.Cell(1, 3).Range
    pRng.MoveEnd wdCharacter, -1
    pRng.Collapse wdCollapseEnd
    pRng.Text = "Persamaan "
    pRng.Font.Hidden = True
    pRng.Font.Bold = False

    Set pRng = tbl.Cell(1, 3).Range
    pRng.MoveEnd wdCharacter, -1
    pRng.Collapse wdCollapseEnd
    pRng.Text = "("
    pRng.Font.Hidden = False
    pRng.Font.Bold = False

    Set pRng = tbl.Cell(1, 3).Range
    pRng.MoveEnd wdCharacter, -1
    pRng.Collapse wdCollapseEnd
    Dim fBab As Field
    Set fBab = doc.Fields.Add(Range:=pRng, Type:=wdFieldEmpty, Text:="SEQ Bab \c", PreserveFormatting:=False)
    fBab.Code.Font.Hidden = False
    fBab.Result.Font.Hidden = False
    fBab.Result.Font.Bold = False

    Set pRng = tbl.Cell(1, 3).Range
    pRng.MoveEnd wdCharacter, -1
    pRng.Collapse wdCollapseEnd
    pRng.Text = "."
    pRng.Font.Hidden = False
    pRng.Font.Bold = False

    Set pRng = tbl.Cell(1, 3).Range
    pRng.MoveEnd wdCharacter, -1
    pRng.Collapse wdCollapseEnd
    Dim fRum As Field
    Set fRum = doc.Fields.Add(Range:=pRng, Type:=wdFieldEmpty, Text:="SEQ Rumus \s 1", PreserveFormatting:=False)
    fRum.Code.Font.Hidden = False
    fRum.Result.Font.Hidden = False
    fRum.Result.Font.Bold = False

    Set pRng = tbl.Cell(1, 3).Range
    pRng.MoveEnd wdCharacter, -1
    pRng.Collapse wdCollapseEnd
    pRng.Text = ")"
    pRng.Font.Hidden = False
    pRng.Font.Bold = False

    If Len(judul) > 0 Then
        Set pRng = tbl.Cell(1, 3).Range
        pRng.MoveEnd wdCharacter, -1
        pRng.Collapse wdCollapseEnd
        pRng.Text = " " & judul
        pRng.Font.Hidden = True
        pRng.Font.Bold = False
    End If

    tbl.Cell(1, 3).Range.Fields.Update

    If hasExistingEq Then
        Dim afterTbl As Range
        Set afterTbl = tbl.Range.Duplicate
        afterTbl.Collapse wdCollapseEnd
        afterTbl.Select
    Else
        If tbl.Cell(1, 2).Range.OMaths.Count > 0 Then
            tbl.Cell(1, 2).Range.OMaths(1).Range.Select
        Else
            tbl.Cell(1, 2).Range.Select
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

    ' Seleksi judul agar user dapat langsung mengetik judul baru dengan mudah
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
' 4. REFRESH SEMUA FIELD & NOMOR DI SELURUH DOKUMEN
' ==============================================================================
Sub UpdateSemuaNomorDokumen()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "UpdateSemuaNomorDokumen"

    Dim doc As Document
    Set doc = ActiveDocument
    Dim errNum As Long, errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Update Semua Nomor & Field")
    BeginFastMode True, "Memperbarui semua field & nomor dokumen..."
    On Error GoTo CleanUpUpdateFields

    ' 1. Single fast pass across all StoryRanges (Body, Headers, Footers, Footnotes, etc.)
    Dim storyRng As Range
    For Each storyRng In doc.StoryRanges
        Do
            If storyRng.Fields.Count > 0 Then
                storyRng.Fields.Update
            End If
            Set storyRng = storyRng.NextStoryRange
        Loop While Not storyRng Is Nothing
    Next storyRng

    ' 2. Update Tables of Contents (TOC)
    UpdateFastStatus "Memperbarui Daftar Isi..."
    Dim toc As TableOfContents
    For Each toc In doc.TablesOfContents
        toc.Update
    Next toc

    ' 3. Update Tables of Figures / Tables (TOF)
    UpdateFastStatus "Memperbarui Daftar Gambar & Tabel..."
    Dim tof As TableOfFigures
    For Each tof In doc.TablesOfFigures
        tof.Update
    Next tof

CleanUpUpdateFields:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0

    If errNum <> 0 Then
        If Not isSilentExecution Then
            MsgBox "Gagal memperbarui field dokumen: " & errDesc, vbExclamation, "Update Nomor"
        End If
    ElseIf Not isRepeatExecution And Not isSilentExecution Then
        MsgBox "Semua field, counter BAB, nomor Gambar/Tabel, Daftar Isi, dan Daftar Tabel berhasil diperbarui!", vbInformation, "Nomor Diperbarui"
    End If
End Sub
