Attribute VB_Name = "modCaptions"
Option Explicit

' ==============================================================================
'  ERZYSH CAPTION & FIELD NUMBERING ENGINE
'  Chapter counter (SEQ Bab), Figure & Table captions with chapter prefix,
'  source attribution, and comprehensive document-wide field updating.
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

    Dim i As Long, p As Paragraph, f As Field, r As Range
    Dim n As Long, sudah As Boolean
    
    Application.ScreenUpdating = False
    
    For i = ActiveDocument.Paragraphs.Count To 1 Step -1
        Set p = ActiveDocument.Paragraphs(i)
        ' Check if outline level is heading 1/2 or text starts with "BAB"
        If p.OutlineLevel <= 3 Or InStr(1, UCase$(Trim$(p.Range.Text)), "BAB") = 1 Then
            Dim cleanHead As String
            cleanHead = UCase$(Trim$(p.Range.Text))
            If Left$(cleanHead, 3) = "BAB" Then
                sudah = False
                For Each f In p.Range.Fields
                    If f.Type = wdFieldSequence Then
                        If InStr(1, f.Code.Text, "seq bab", vbTextCompare) > 0 Then sudah = True
                    End If
                Next f
                
                If Not sudah Then
                    Set r = p.Range
                    r.Collapse wdCollapseStart
                    ActiveDocument.Fields.Add r, wdFieldEmpty, "SEQ Bab \h", False
                    n = n + 1
                End If
            End If
        End If
    Next i
    
    ActiveDocument.Fields.Update
    Application.ScreenUpdating = True
    
    MsgBox n & " Counter BAB berhasil dipasang." & vbCrLf & _
           "(Jika 0, counter sudah pernah dipasang sebelumnya)", vbInformation, "Counter BAB Erzysh"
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
        judul = InputBox("Masukkan Judul Gambar (atau biarkan kosong untuk diedit langsung):", "Caption Gambar", "Judul gambar")
        If StrPtr(judul) = 0 Then Exit Sub
        If Len(Trim$(judul)) = 0 Then judul = "Judul gambar"
    End If
    
    SisipCaptionBab "Gambar", "Gambar", judul
End Sub

Sub SisipCaptionTabel()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "SisipCaptionTabel"
    
    Dim judul As String
    If isRepeatExecution Then
        judul = "Judul tabel"
    Else
        judul = InputBox("Masukkan Judul Tabel (atau biarkan kosong untuk diedit langsung):", "Caption Tabel", "Judul tabel")
        If StrPtr(judul) = 0 Then Exit Sub
        If Len(Trim$(judul)) = 0 Then judul = "Judul tabel"
    End If
    
    SisipCaptionBab "Tabel", "Tabel", judul
End Sub

Sub SisipCaptionPersamaan()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "SisipCaptionPersamaan"
    
    Dim selRng As Range
    Set selRng = Selection.Range
    
    ' Format: ( [Bab].[Persamaan] )
    selRng.Text = "("
    selRng.Collapse wdCollapseEnd
    ActiveDocument.Fields.Add selRng, wdFieldEmpty, "SEQ Bab \c", False
    
    Set selRng = Selection.Range
    selRng.Collapse wdCollapseEnd
    selRng.Text = "."
    selRng.Collapse wdCollapseEnd
    ActiveDocument.Fields.Add selRng, wdFieldEmpty, "SEQ Persamaan \s 1", False
    
    Set selRng = Selection.Range
    selRng.Collapse wdCollapseEnd
    selRng.Text = ")"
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
    
    Dim selRng As Range
    Set selRng = Selection.Range
    
    ' Format: (Sumber: [teksSumber])
    ' Tanda kurung tegak, "Sumber: " miring, isi teks tegak
    selRng.ParagraphFormat.Alignment = wdAlignParagraphCenter
    
    selRng.Text = "("
    selRng.Font.Italic = False
    selRng.Collapse wdCollapseEnd
    
    selRng.Text = "Sumber: "
    selRng.Font.Italic = True
    selRng.Collapse wdCollapseEnd
    
    selRng.Text = teksSumber & ")"
    selRng.Font.Italic = False
End Sub

Private Sub SisipCaptionBab(ByVal labelName As String, ByVal seqName As String, ByVal judul As String)
    Dim selRng As Range
    Set selRng = Selection.Range
    
    ' Pastikan paragraf rata tengah
    selRng.ParagraphFormat.Alignment = wdAlignParagraphCenter
    
    ' 1. Label Teks (Tebal)
    selRng.Text = labelName & " "
    selRng.Font.Bold = True
    selRng.Font.Italic = False
    selRng.Collapse wdCollapseEnd
    
    ' 2. Field SEQ Bab
    ActiveDocument.Fields.Add selRng, wdFieldEmpty, "SEQ Bab \c", False
    
    ' 3. Tanda Titik Pemisah
    Set selRng = Selection.Range
    selRng.Collapse wdCollapseEnd
    selRng.Text = "."
    selRng.Font.Bold = True
    selRng.Collapse wdCollapseEnd
    
    ' 4. Field SEQ Item
    ActiveDocument.Fields.Add selRng, wdFieldEmpty, "SEQ " & seqName & " \s 1", False
    
    ' 5. Spasi dan Judul (Font Reguler)
    Set selRng = Selection.Range
    selRng.Collapse wdCollapseEnd
    selRng.Text = " " & judul
    selRng.Font.Bold = False
    selRng.Font.Italic = False
    
    ' Seleksi judul agar user bisa langsung mengetik judul baru jika diinginkan
    Dim titleRng As Range
    Set titleRng = ActiveDocument.Range(selRng.Start + 1, selRng.End)
    titleRng.Select
End Sub

' ==============================================================================
' 3. REFRESH SEMUA FIELD & NOMOR DI SELURUH DOKUMEN
' ==============================================================================
Sub UpdateSemuaNomorDokumen()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "UpdateSemuaNomorDokumen"

    Dim doc As Document
    Set doc = ActiveDocument
    
    Application.ScreenUpdating = False
    
    ' 1. Update Body Fields
    doc.Fields.Update
    
    ' 2. Update Headers & Footers across all Sections
    Dim sec As Section
    Dim hdr As HeaderFooter
    For Each sec In doc.Sections
        For Each hdr In sec.Headers
            If hdr.Exists Then hdr.Range.Fields.Update
        Next hdr
        For Each hdr In sec.Footers
            If hdr.Exists Then hdr.Range.Fields.Update
        Next hdr
    Next sec
    
    ' 3. Update Tables of Contents (TOC)
    Dim toc As TableOfContents
    For Each toc In doc.TablesOfContents
        toc.Update
    Next toc
    
    ' 4. Update Tables of Figures / Tables (TOF)
    Dim tof As TableOfFigures
    For Each tof In doc.TablesOfFigures
        tof.Update
    Next tof

    Application.ScreenUpdating = True
    
    MsgBox "Semua field, counter BAB, nomor Gambar/Tabel, Daftar Isi, dan Daftar Tabel berhasil diperbarui!", vbInformation, "Nomor Diperbarui"
End Sub
