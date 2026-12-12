Attribute VB_Name = "modTemplates"
Option Explicit

' ==============================================================================
'  ERZYSH ACADEMIC & THESIS TEMPLATE GENERATOR
'  Developer : Rilaptra (goodgamerizqi@gmail.com)
'  Provides complete thesis skeleton generator, standard Indonesian cover page,
'  advisor approval sheet, originality declaration, and automated TOC/TOF builder.
'  Secured: Exclusive to Owner (Rilaptra) or Pro License.
' ==============================================================================

' ==============================================================================
' 1. BUAT TEMPLATE STRUKTUR SKRIPSI LENGKAP
' ==============================================================================
Sub BuatTemplateSkripsiLengkap()
    If Documents.Count = 0 Then Documents.Add
    CatatMacroTerakhir "BuatTemplateSkripsiLengkap"

    Dim doc As Document
    Set doc = ActiveDocument

    Dim promptMsg As String
    promptMsg = "BUAT TEMPLATE SKRIPSI / LAPORAN TEKNIK LENGKAP" & vbCrLf & vbCrLf & _
                "Apakah Anda ingin membuat struktur dokumen skripsi lengkap?" & vbCrLf & _
                "(Cover, Lembar Pengesahan, Pernyataan Keaslian, Abstrak ID/EN, " & vbCrLf & _
                "Daftar Isi, Daftar Gambar, Daftar Tabel, BAB I s/d BAB V, dan Daftar Pustaka)"

    If Not isRepeatExecution And Not isSilentExecution Then
        If MsgBox(promptMsg, vbQuestion + vbYesNo, "Template Skripsi Erzysh") = vbNo Then Exit Sub
    End If

    Dim errNum As Long
    Dim errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Buat Template Skripsi Lengkap")
    BeginFastMode True, "Membuat template skripsi lengkap..."
    On Error GoTo CleanUpTplFull

    ' 1. Atur Margin Skripsi Standar (Kiri 4, Atas 4, Kanan 3, Bawah 3 cm)
    With doc.PageSetup
        .PaperSize = wdPaperA4
        .TopMargin = CentimetersToPoints(4)
        .LeftMargin = CentimetersToPoints(4)
        .BottomMargin = CentimetersToPoints(3)
        .RightMargin = CentimetersToPoints(3)
        .HeaderDistance = CentimetersToPoints(1.5)
        .FooterDistance = CentimetersToPoints(1.5)
    End With

    ' Standarisasi style Normal
    With doc.Styles(wdStyleNormal).Font
        .Name = "Times New Roman"
        .Size = 12
    End With
    With doc.Styles(wdStyleNormal).ParagraphFormat
        .LineSpacingRule = wdLineSpace1pt5
        .SpaceBefore = 0
        .SpaceAfter = 0
        .Alignment = wdAlignParagraphJustify
    End With

    Dim rng As Range
    Set rng = Selection.Range
    If rng.Start < rng.End Then rng.Text = ""
    rng.Collapse wdCollapseStart

    Dim indent1Cm As Single
    indent1Cm = CentimetersToPoints(1)

    ' --- HALAMAN 1: COVER SKRIPSI ---
    UpdateFastStatus "Membuat halaman cover..."
    SisipKontenCover rng
    rng.InsertBreak wdPageBreak
    rng.Collapse wdCollapseEnd

    ' --- HALAMAN 2: LEMBAR PENGESAHAN ---
    UpdateFastStatus "Membuat lembar pengesahan..."
    SisipKontenPengesahan doc, rng
    rng.InsertBreak wdPageBreak
    rng.Collapse wdCollapseEnd

    ' --- HALAMAN 3: PERNYATAAN KEASLIAN ---
    UpdateFastStatus "Membuat pernyataan keaslian..."
    SisipKontenOrisinalitas rng, indent1Cm
    rng.InsertBreak wdPageBreak
    rng.Collapse wdCollapseEnd

    ' --- HALAMAN 4: ABSTRAK (INDONESIA) ---
    UpdateFastStatus "Membuat halaman abstrak..."
    AppendRangeText rng, "ABSTRAK" & vbCr & vbCr, wdAlignParagraphCenter, "Times New Roman", 14, 1, 0, 0
    AppendRangeText rng, "[Tuliskan ringkasan penelitian di sini yang mencakup latar belakang permasalahan, tujuan utama, metode penelitian/pengujian yang digunakan, hasil temuan kuantitatif signifikan, dan kesimpulan akhir secara komprehensif maksimal 250 kata.]" & vbCr & vbCr, _
        wdAlignParagraphJustify, "Times New Roman", 12, 0, 0, indent1Cm
    AppendRangeText rng, "Kata Kunci: ", wdAlignParagraphJustify, "Times New Roman", 12, 1, 0, 0
    AppendRangeText rng, "Struktur Baja, Sambungan Baut, Beban Siklik, Perilaku Histeresis, BJ 41." & vbCr, _
        wdAlignParagraphJustify, "Times New Roman", 12, 0, 0, 0
    rng.InsertBreak wdPageBreak
    rng.Collapse wdCollapseEnd

    ' --- HALAMAN 5: ABSTRACT (ENGLISH) ---
    AppendRangeText rng, "ABSTRACT" & vbCr & vbCr, wdAlignParagraphCenter, "Times New Roman", 14, 1, 0, 0
    AppendRangeText rng, "[Provide a concise English synthesis of the research including research problem, main objectives, methodology, key findings, and practical engineering conclusions in maximum 250 words.]" & vbCr & vbCr, _
        wdAlignParagraphJustify, "Times New Roman", 12, 0, 1, indent1Cm
    AppendRangeText rng, "Keywords: ", wdAlignParagraphJustify, "Times New Roman", 12, 1, 0, 0
    AppendRangeText rng, "Steel Structures, Bolted Connections, Cyclic Loading, Hysteresis Behavior, Structural Engineering." & vbCr, _
        wdAlignParagraphJustify, "Times New Roman", 12, 0, 1, 0
    rng.InsertBreak wdPageBreak
    rng.Collapse wdCollapseEnd

    ' --- HALAMAN 6: KATA PENGANTAR ---
    AppendRangeText rng, "KATA PENGANTAR" & vbCr & vbCr, wdAlignParagraphCenter, "Times New Roman", 14, 1, 0, 0
    AppendRangeText rng, "Puji dan syukur penulis panjatkan ke hadirat Tuhan Yang Maha Esa atas segala rahmat dan karunia-Nya sehingga penyusunan skripsi ini dapat diselesaikan dengan baik. Penyusunan laporan ini ditujukan untuk memenuhi salah satu syarat kelulusan program sarjana." & vbCr & _
        "Penulis menyampaikan terima kasih yang sebesar-besarnya kepada seluruh pihak, dosen pembimbing, serta keluarga yang senantiasa memberikan bimbingan dan dukungan moril maupun materiil." & vbCr, _
        wdAlignParagraphJustify, "Times New Roman", 12, 0, 0, indent1Cm
    rng.InsertBreak wdPageBreak
    rng.Collapse wdCollapseEnd

    ' --- HALAMAN 7: DAFTAR ISI ---
    UpdateFastStatus "Membuat Daftar Isi otomatis..."
    AppendRangeText rng, "DAFTAR ISI" & vbCr & vbCr, wdAlignParagraphCenter, "Times New Roman", 14, 1, 0, 0

    Dim toc As TableOfContents
    Set toc = doc.TablesOfContents.Add(Range:=rng, RightAlignPageNumbers:=True, _
        UseHeadingStyles:=True, UpperHeadingLevel:=1, LowerHeadingLevel:=3, _
        IncludePageNumbers:=True, AddedStyles:="")
    rng.SetRange toc.Range.End, toc.Range.End
    rng.Collapse wdCollapseEnd
    AppendRangeText rng, vbCr, wdAlignParagraphLeft, "Times New Roman", 12, 0, 0, 0
    rng.InsertBreak wdPageBreak
    rng.Collapse wdCollapseEnd

    ' --- STRUKTUR BAB I S/D V ---
    UpdateFastStatus "Membuat struktur BAB I s/d BAB V..."
    SisipStrukturBabLengkap doc, rng, indent1Cm

    rng.Select

    ' Pasang Counter BAB tersembunyi
    UpdateFastStatus "Memasang counter BAB & memperbarui field..."
    PasangCounterBab

    ' Update semua field nomor dan daftar isi
    doc.Fields.Update

CleanUpTplFull:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0

    If errNum <> 0 Then
        If Not isSilentExecution Then
            MsgBox "Gagal membuat template skripsi: " & errDesc, vbExclamation, "Erzysh Template Generator"
        End If
    ElseIf Not isRepeatExecution And Not isSilentExecution Then
        MsgBox "Template Skripsi Lengkap berhasil dibuat!" & vbCrLf & vbCrLf & _
               "- Margin standar A4 (4-4-3-3 cm)" & vbCrLf & _
               "- Cover & Lembar Pengesahan" & vbCrLf & _
               "- Pernyataan Orisinalitas & Abstrak ID/EN" & vbCrLf & _
               "- Daftar Isi Otomatis" & vbCrLf & _
               "- BAB I s/d BAB V dengan Heading 1 & Heading 2" & vbCrLf & _
               "- Counter Bab & Nomor otomatis aktif", vbInformation, "Erzysh Template Generator"
    End If
End Sub

' ==============================================================================
' 2. PEMBUAT HALAMAN COVER & PENGESAHAN TERPISAH
' ==============================================================================
Sub BuatCoverSkripsi()
    If Documents.Count = 0 Then Documents.Add
    CatatMacroTerakhir "BuatCoverSkripsi"

    Dim errNum As Long
    Dim errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Buat Cover Skripsi")
    BeginFastMode True, "Membuat halaman cover..."
    On Error GoTo CleanUpCover

    Dim rng As Range
    Set rng = Selection.Range
    If rng.Start < rng.End Then rng.Text = ""
    rng.Collapse wdCollapseStart

    SisipKontenCover rng
    rng.Select

CleanUpCover:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0

    If errNum <> 0 Then
        If Not isSilentExecution Then MsgBox "Gagal membuat cover: " & errDesc, vbExclamation, "Cover Skripsi"
    ElseIf Not isRepeatExecution And Not isSilentExecution Then
        MsgBox "Halaman Cover berhasil dibuat!", vbInformation, "Cover Selesai"
    End If
End Sub

Sub BuatHalamanPengesahan()
    If Documents.Count = 0 Then Documents.Add
    CatatMacroTerakhir "BuatHalamanPengesahan"

    Dim errNum As Long
    Dim errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Buat Lembar Pengesahan")
    BeginFastMode True, "Membuat lembar pengesahan..."
    On Error GoTo CleanUpPengesahan

    Dim rng As Range
    Set rng = Selection.Range
    If rng.Start < rng.End Then rng.Text = ""
    rng.Collapse wdCollapseStart

    SisipKontenPengesahan ActiveDocument, rng
    rng.Select

CleanUpPengesahan:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0

    If errNum <> 0 Then
        If Not isSilentExecution Then MsgBox "Gagal membuat lembar pengesahan: " & errDesc, vbExclamation, "Lembar Pengesahan"
    ElseIf Not isRepeatExecution And Not isSilentExecution Then
        MsgBox "Lembar Pengesahan berhasil dibuat!", vbInformation, "Pengesahan Selesai"
    End If
End Sub

Sub BuatDaftarIsiOtomatis()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "BuatDaftarIsiOtomatis"

    Dim doc As Document
    Set doc = ActiveDocument
    Dim errNum As Long
    Dim errDesc As String
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Buat Daftar Isi Otomatis")
    BeginFastMode True, "Membuat Daftar Isi otomatis..."
    On Error GoTo CleanUpTOC

    Dim rng As Range
    Set rng = Selection.Range
    If rng.Start < rng.End Then rng.Text = ""
    rng.Collapse wdCollapseStart

    AppendRangeText rng, "DAFTAR ISI" & vbCr & vbCr, wdAlignParagraphCenter, "Times New Roman", 14, 1, 0, 0

    Dim toc As TableOfContents
    Set toc = doc.TablesOfContents.Add(Range:=rng, RightAlignPageNumbers:=True, _
        UseHeadingStyles:=True, UpperHeadingLevel:=1, LowerHeadingLevel:=3, _
        IncludePageNumbers:=True)
    rng.SetRange toc.Range.End, toc.Range.End
    rng.Collapse wdCollapseEnd
    rng.Select

CleanUpTOC:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0

    If errNum <> 0 Then
        If Not isSilentExecution Then MsgBox "Gagal membuat Daftar Isi: " & errDesc, vbExclamation, "Daftar Isi"
    ElseIf Not isRepeatExecution And Not isSilentExecution Then
        MsgBox "Daftar Isi Otomatis berhasil disisipkan. Tekan F9 atau tombol 'Update Semua' untuk menyegarkan nomor halaman.", vbInformation, "Daftar Isi"
    End If
End Sub

' ==============================================================================
' INTERNAL RANGE-BASED CONTENT BUILDERS
' ==============================================================================
Private Sub AppendRangeText(ByVal rng As Range, ByVal txt As String, _
                            ByVal align As WdParagraphAlignment, ByVal fontName As String, _
                            ByVal fontSize As Single, ByVal isBold As Integer, _
                            ByVal isItalic As Integer, ByVal firstLinePt As Single, _
                            Optional ByVal leftIndentPt As Single = 0, _
                            Optional ByVal spaceBeforePt As Single = 0, _
                            Optional ByVal spaceAfterPt As Single = 0, _
                            Optional ByVal lineRule As WdLineSpacing = wdLineSpace1pt5, _
                            Optional ByVal paraStyle As Style = Nothing)
    rng.InsertAfter txt
    If Not paraStyle Is Nothing Then
        rng.Style = paraStyle
    End If
    With rng.Font
        .Name = fontName
        .Size = fontSize
        If isBold >= 0 Then .Bold = (isBold = 1)
        If isItalic >= 0 Then .Italic = (isItalic = 1)
    End With
    With rng.ParagraphFormat
        .Alignment = align
        .LineSpacingRule = lineRule
        .SpaceBefore = spaceBeforePt
        .SpaceAfter = spaceAfterPt
        .LeftIndent = leftIndentPt
        .FirstLineIndent = firstLinePt
    End With
    rng.Collapse wdCollapseEnd
End Sub

Private Sub SisipKontenCover(ByVal rng As Range)
    Dim coverTitle As String
    Dim coverCourse As String
    Dim coverAuthor As String
    coverTitle = UCase$(GetCachedErzyshMeta("Title", "ANALISIS PERILAKU STRUKTUR DAN SAMBUNGAN BAJA" & vbCr & "DENGAN METODE ELEMEN HINGGA BERBASIS TEKNIK"))
    coverCourse = GetCachedErzyshMeta("Course", "")
    coverAuthor = GetCachedErzyshMeta("Author", "SHEVA RIZQI ALAPTRA")

    ' 1. Judul Skripsi / Laporan
    AppendRangeText rng, coverTitle & vbCr & vbCr, _
        wdAlignParagraphCenter, "Times New Roman", 14, 1, 0, 0, 0, 0, 0, wdLineSpaceSingle

    ' 2. Jenis Karya
    AppendRangeText rng, IIf(Len(coverCourse) > 0, "LAPORAN / SKRIPSI — " & UCase$(coverCourse), "SKRIPSI") & vbCr & vbCr, _
        wdAlignParagraphCenter, "Times New Roman", 12, 1, 0, 0, 0, 0, 0, wdLineSpaceSingle

    ' 3. Keterangan Pengajuan
    AppendRangeText rng, "Diajukan sebagai salah satu syarat untuk memperoleh gelar Sarjana Teknik (S.T.)" & vbCr & vbCr & vbCr, _
        wdAlignParagraphCenter, "Times New Roman", 12, 0, 0, 0, 0, 0, 0, wdLineSpaceSingle

    ' 4. Kotak Logo Placeholder
    AppendRangeText rng, "[TEMPAT LOGO INSTANSI / UNIVERSITAS]" & vbCr & "(Ukuran Rekomendasi: 5 cm x 5 cm)" & vbCr & vbCr & vbCr, _
        wdAlignParagraphCenter, "Times New Roman", 12, 1, 0, 0, 0, 0, 0, wdLineSpaceSingle

    ' 5. Nama dan NIM Mahasiswa
    AppendRangeText rng, "Disusun oleh:" & vbCr, _
        wdAlignParagraphCenter, "Times New Roman", 12, 0, 0, 0, 0, 0, 0, wdLineSpaceSingle
    AppendRangeText rng, coverAuthor & vbCr & "NIM: 21010120140001" & vbCr & vbCr & vbCr, _
        wdAlignParagraphCenter, "Times New Roman", 12, 1, 0, 0, 0, 0, 0, wdLineSpaceSingle

    ' 6. Fakultas dan Universitas
    AppendRangeText rng, "JURUSAN TEKNIK SIPIL" & vbCr & _
                         "FAKULTAS TEKNIK" & vbCr & _
                         "UNIVERSITAS TIDAR" & vbCr & _
                         CStr(Year(Date)), _
        wdAlignParagraphCenter, "Times New Roman", 13, 1, 0, 0, 0, 0, 0, wdLineSpaceSingle
End Sub

Private Sub SisipKontenPengesahan(ByVal doc As Document, ByVal rng As Range)
    AppendRangeText rng, "HALAMAN PENGESAHAN" & vbCr & vbCr, _
        wdAlignParagraphCenter, "Times New Roman", 14, 1, 0, 0

    AppendRangeText rng, "Skripsi dengan judul ""ANALISIS PERILAKU STRUKTUR DAN SAMBUNGAN BAJA DENGAN METODE ELEMEN HINGGA BERBASIS TEKNIK"" yang disusun oleh SHEVA RIZQI ALAPTRA (NIM: 21010120140001), telah dipertahankan di depan Tim Penguji pada tanggal " & Format(Date, "dd mmmm yyyy") & " dan dinyatakan telah memenuhi syarat kelulusan." & vbCr & vbCr, _
        wdAlignParagraphJustify, "Times New Roman", 12, 0, 0, 0

    ' Tabel Tanda Tangan Pembimbing & Penguji (Tanpa Border)
    Dim tbl As Table
    Set tbl = doc.Tables.Add(Range:=rng, NumRows:=4, NumColumns:=2)
    tbl.Borders.Enable = False
    tbl.Rows.Alignment = wdAlignRowCenter
    tbl.AutoFitBehavior wdAutoFitWindow

    tbl.Cell(1, 1).Range.Text = "Menyetujui," & vbCrLf & "Dosen Pembimbing I,"
    tbl.Cell(1, 2).Range.Text = "Menyetujui," & vbCrLf & "Dosen Pembimbing II,"
    tbl.Cell(2, 1).Range.Text = vbCrLf & vbCrLf & vbCrLf
    tbl.Cell(2, 2).Range.Text = vbCrLf & vbCrLf & vbCrLf
    tbl.Cell(3, 1).Range.Text = "Dr. Ir. Pembimbing Satu, M.T." & vbCrLf & "NIP. 197501012000031001"
    tbl.Cell(3, 2).Range.Text = "Ir. Pembimbing Dua, Ph.D." & vbCrLf & "NIP. 198002022005012002"

    tbl.Range.Font.Name = "Times New Roman"
    tbl.Range.Font.Size = 11
    tbl.Range.ParagraphFormat.Alignment = wdAlignParagraphCenter

    rng.SetRange tbl.Range.End, tbl.Range.End
    rng.Collapse wdCollapseEnd
End Sub

Private Sub SisipKontenOrisinalitas(ByVal rng As Range, ByVal indent1Cm As Single)
    AppendRangeText rng, "PERNYATAAN KEASLIAN KARYA ILMIAH" & vbCr & vbCr, _
        wdAlignParagraphCenter, "Times New Roman", 14, 1, 0, 0

    AppendRangeText rng, "Saya yang bertanda tangan di bawah ini menyatakan dengan sesungguhnya bahwa skripsi ini adalah hasil karya penelitian saya sendiri, dan seluruh sumber yang dikutip maupun dirujuk telah saya nyatakan dengan benar dan dicantumkan dalam daftar pustaka." & vbCr & _
                         "Apabila di kemudian hari terbukti atau dapat dibuktikan bahwa sebagian atau seluruh bagian dari skripsi ini merupakan hasil plagiasi atau karya orang lain tanpa rujukan resmi, saya bersedia menerima sanksi akademik sesuai dengan peraturan perundang-undangan yang berlaku." & vbCr & vbCr, _
        wdAlignParagraphJustify, "Times New Roman", 12, 0, 0, indent1Cm

    ' Kolom Materai & Tanda Tangan
    AppendRangeText rng, "Semarang, " & Format(Date, "dd mmmm yyyy") & vbCr & vbCr & vbCr & _
                         "[Materai Rp10.000]" & vbCr & vbCr & vbCr & _
                         "SHEVA RIZQI ALAPTRA" & vbCr & _
                         "NIM. 21010120140001" & vbCr, _
        wdAlignParagraphRight, "Times New Roman", 12, 0, 0, 0
End Sub

Private Sub SisipStrukturBabLengkap(ByVal doc As Document, ByVal rng As Range, ByVal indent1Cm As Single)
    SisipSatuBab doc, rng, indent1Cm, "BAB I", "PENDAHULUAN", Array( _
        "1.1 Latar Belakang Masalah", _
        "1.2 Rumusan Masalah", _
        "1.3 Batasan Masalah", _
        "1.4 Tujuan Penelitian", _
        "1.5 Manfaat Penelitian", _
        "1.6 Sistematika Penulisan")

    rng.InsertBreak wdPageBreak
    rng.Collapse wdCollapseEnd

    SisipSatuBab doc, rng, indent1Cm, "BAB II", "TINJAUAN PUSTAKA DAN LANDASAN TEORI", Array( _
        "2.1 Penelitian Terdahulu", _
        "2.2 Perilaku Mekanik Baja Struktural BJ 41", _
        "2.3 Teori Sambungan Baut Mutu Tinggi", _
        "2.4 Pemodelan Elemen Hingga Non-Linier")

    rng.InsertBreak wdPageBreak
    rng.Collapse wdCollapseEnd

    SisipSatuBab doc, rng, indent1Cm, "BAB III", "METODOLOGI PENELITIAN", Array( _
        "3.1 Diagram Alir Penelitian", _
        "3.2 Objek dan Parameter Penelitian", _
        "3.3 Prosedur Pengujian dan Simulasi Numerik", _
        "3.4 Validasi Model dan Kalibrasi Parameter")

    rng.InsertBreak wdPageBreak
    rng.Collapse wdCollapseEnd

    SisipSatuBab doc, rng, indent1Cm, "BAB IV", "HASIL DAN PEMBAHASAN", Array( _
        "4.1 Hasil Pengujian dan Kurva Histeresis", _
        "4.2 Pembahasan Pola Keruntuhan Sambungan", _
        "4.3 Evaluasi Kapasitas Disipasi Energi", _
        "4.4 Perbandingan Hasil Numerik dan Eksperimental")

    rng.InsertBreak wdPageBreak
    rng.Collapse wdCollapseEnd

    SisipSatuBab doc, rng, indent1Cm, "BAB V", "KESIMPULAN DAN SARAN", Array( _
        "5.1 Kesimpulan", _
        "5.2 Saran untuk Penelitian Selanjutnya")

    rng.InsertBreak wdPageBreak
    rng.Collapse wdCollapseEnd

    ' DAFTAR PUSTAKA
    AppendRangeText rng, "DAFTAR PUSTAKA" & vbCr & vbCr, _
        wdAlignParagraphCenter, "Times New Roman", 14, 1, 0, 0
    AppendRangeText rng, "Badan Standardisasi Nasional. (2020). SNI 1729:2020 Spesifikasi untuk Bangunan Gedung Baja Struktural. Jakarta: BSN." & vbCr & _
                         "Salmon, C. G., Johnson, J. E., & Malhas, F. A. (2009). Steel Structures: Design and Behavior (5th ed.). Upper Saddle River: Pearson Prentice Hall." & vbCr, _
        wdAlignParagraphJustify, "Times New Roman", 12, 0, 0, -indent1Cm, indent1Cm
End Sub

Private Sub SisipSatuBab(ByVal doc As Document, ByVal rng As Range, ByVal indent1Cm As Single, _
                         ByVal kodeBab As String, ByVal judulBab As String, ByVal subBabs As Variant)
    Dim h1Style As Style
    Dim h2Style As Style
    Dim normStyle As Style
    Set h1Style = doc.Styles(wdStyleHeading1)
    Set h2Style = doc.Styles(wdStyleHeading2)
    Set normStyle = doc.Styles(wdStyleNormal)

    ' Judul BAB (Heading 1)
    AppendRangeText rng, kodeBab & vbCr & judulBab & vbCr & vbCr, _
        wdAlignParagraphCenter, "Times New Roman", 14, 1, 0, 0, 0, 0, 12, wdLineSpaceSingle, h1Style

    ' Isi sub-bab
    Dim i As Long
    For i = LBound(subBabs) To UBound(subBabs)
        AppendRangeText rng, CStr(subBabs(i)) & vbCr, _
            wdAlignParagraphLeft, "Times New Roman", 12, 1, 0, 0, 0, 12, 6, wdLineSpace1pt5, h2Style

        AppendRangeText rng, "[Tuliskan penjelasan dan narasi teknis ilmiah untuk bagian " & CStr(subBabs(i)) & " di sini secara runtut, logis, dan didukung referensi terkini.]" & vbCr, _
            wdAlignParagraphJustify, "Times New Roman", 12, 0, 0, indent1Cm, 0, 0, 0, wdLineSpace1pt5, normStyle
    Next i
End Sub
