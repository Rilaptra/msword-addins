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
' 2. SISIP CAPTION (GAMBAR, TABEL, PERSAMAAN, SUMBER)
' ==============================================================================
Sub SisipCaptionGambar()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "SisipCaptionGambar"

    Dim judul As String
    If isRepeatExecution Then
        judul = "Judul gambar"
    Else
        judul = InputBox("Masukkan Judul Gambar (atau biarkan default untuk langsung diedit):", "Caption Gambar", "Judul gambar")
        If StrPtr(judul) = 0 Then Exit Sub
        If Len(Trim$(judul)) = 0 Then judul = "Judul gambar"
    End If

    Dim errNum As Long, errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Sisip Caption Gambar")
    BeginFastMode False, "Menyisipkan caption gambar..."
    On Error GoTo CleanUpCapGam
    SisipCaptionBab LABEL_GBR, LABEL_GBR, judul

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

    Dim judul As String
    If isRepeatExecution Then
        judul = "Judul tabel"
    Else
        judul = InputBox("Masukkan Judul Tabel (atau biarkan default untuk langsung diedit):", "Caption Tabel", "Judul tabel")
        If StrPtr(judul) = 0 Then Exit Sub
        If Len(Trim$(judul)) = 0 Then judul = "Judul tabel"
    End If

    Dim errNum As Long, errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Sisip Caption Tabel")
    BeginFastMode False, "Menyisipkan caption tabel..."
    On Error GoTo CleanUpCapTab
    SisipCaptionBab LABEL_TBL, LABEL_TBL, judul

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

Sub SisipCaptionPersamaan()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "SisipCaptionPersamaan"

    Dim errNum As Long, errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Sisip Caption Persamaan")
    BeginFastMode False, "Menyisipkan caption persamaan..."
    On Error GoTo CleanUpCapEq

    Dim doc As Document
    Set doc = ActiveDocument
    Dim rng As Range
    Set rng = Selection.Range

    rng.ParagraphFormat.Alignment = wdAlignParagraphRight
    With rng.Font
        .Name = "Times New Roman"
        .Bold = False
        .Italic = False
    End With
    rng.Text = "(.)"

    Dim afterRng As Range
    Set afterRng = doc.Range(rng.End, rng.End)
    Dim posDot As Long
    posDot = rng.Start + 2

    doc.Fields.Add Range:=doc.Range(posDot, posDot), Type:=wdFieldEmpty, Text:="SEQ " & LABEL_EQ & " \s 1", PreserveFormatting:=False
    doc.Fields.Add Range:=doc.Range(rng.Start + 1, rng.Start + 1), Type:=wdFieldEmpty, Text:="SEQ Bab \c", PreserveFormatting:=False

    afterRng.Select

CleanUpCapEq:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0
    If errNum <> 0 And Not isSilentExecution Then
        MsgBox "Gagal menyisipkan caption persamaan: " & errDesc, vbExclamation, "Caption Persamaan"
    End If
End Sub

Sub SisipCaptionSumber()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "SisipCaptionSumber"

    Dim teksSumber As String
    If isRepeatExecution Then
        teksSumber = "Penulis, " & Year(Date)
    Else
        teksSumber = InputBox("Masukkan rujukan sumber (contoh: Penulis, 2026 atau SNI 1729:2020):", "Sumber Caption", "Penulis, " & Year(Date))
        If StrPtr(teksSumber) = 0 Then Exit Sub
        If Len(Trim$(teksSumber)) = 0 Then teksSumber = "Penulis, " & Year(Date)
    End If

    Dim errNum As Long, errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Sisip Caption Sumber")
    BeginFastMode False, "Menyisipkan caption sumber..."
    On Error GoTo CleanUpCapSum

    ' Format: (Sumber: [teksSumber])
    ' Tanda kurung tegak, "Sumber: " miring, isi teks tegak
    Dim doc As Document
    Set doc = ActiveDocument
    Dim rng As Range
    Set rng = Selection.Range

    rng.ParagraphFormat.Alignment = wdAlignParagraphCenter
    With rng.Font
        .Name = "Times New Roman"
        .Size = 10
        .Bold = False
        .Italic = False
    End With
    rng.Text = "(Sumber: " & teksSumber & ")"
    doc.Range(rng.Start + 1, rng.Start + 9).Font.Italic = True

    rng.Collapse wdCollapseEnd
    rng.Select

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
