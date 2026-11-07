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
    If Not CheckFeatureAccess("Template Skripsi Lengkap") Then Exit Sub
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

    Application.ScreenUpdating = False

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

    ' Pindah ke akhir dokumen atau gunakan kursor saat ini
    Dim sel As Selection
    Set sel = Selection

    ' --- HALAMAN 1: COVER SKRIPSI ---
    SisipKontenCover sel

    ' Page Break ke Pengesahan
    sel.InsertBreak wdPageBreak

    ' --- HALAMAN 2: LEMBAR PENGESAHAN ---
    SisipKontenPengesahan sel

    ' Page Break ke Pernyataan Keaslian
    sel.InsertBreak wdPageBreak

    ' --- HALAMAN 3: PERNYATAAN KEASLIAN ---
    SisipKontenOrisinalitas sel

    ' Page Break ke Abstrak ID
    sel.InsertBreak wdPageBreak

    ' --- HALAMAN 4: ABSTRAK (INDONESIA) ---
    sel.ParagraphFormat.Alignment = wdAlignParagraphCenter
    sel.Font.Bold = True
    sel.Font.Size = 14
    sel.TypeText "ABSTRAK"
    sel.TypeParagraph
    sel.TypeParagraph

    sel.Font.Bold = False
    sel.Font.Size = 12
    sel.ParagraphFormat.Alignment = wdAlignParagraphJustify
    sel.ParagraphFormat.FirstLineIndent = CentimetersToPoints(1)
    sel.TypeText "[Tuliskan ringkasan penelitian di sini yang mencakup latar belakang permasalahan, tujuan utama, metode penelitian/pengujian yang digunakan, hasil temuan kuantitatif signifikan, dan kesimpulan akhir secara komprehensif maksimal 250 kata.]"
    sel.TypeParagraph
    sel.TypeParagraph

    sel.ParagraphFormat.FirstLineIndent = 0
    sel.Font.Bold = True
    sel.TypeText "Kata Kunci: "
    sel.Font.Bold = False
    sel.TypeText "Struktur Baja, Sambungan Baut, Beban Siklik, Perilaku Histeresis, BJ 41."
    sel.TypeParagraph

    ' Page Break ke Abstract EN
    sel.InsertBreak wdPageBreak

    ' --- HALAMAN 5: ABSTRACT (ENGLISH) ---
    sel.ParagraphFormat.Alignment = wdAlignParagraphCenter
    sel.Font.Bold = True
    sel.Font.Size = 14
    sel.TypeText "ABSTRACT"
    sel.TypeParagraph
    sel.TypeParagraph

    sel.Font.Bold = False
    sel.Font.Size = 12
    sel.Font.Italic = True
    sel.ParagraphFormat.Alignment = wdAlignParagraphJustify
    sel.ParagraphFormat.FirstLineIndent = CentimetersToPoints(1)
    sel.TypeText "[Provide a concise English synthesis of the research including research problem, main objectives, methodology, key findings, and practical engineering conclusions in maximum 250 words.]"
    sel.TypeParagraph
    sel.TypeParagraph

    sel.ParagraphFormat.FirstLineIndent = 0
    sel.Font.Bold = True
    sel.Font.Italic = False
    sel.TypeText "Keywords: "
    sel.Font.Bold = False
    sel.Font.Italic = True
    sel.TypeText "Steel Structures, Bolted Connections, Cyclic Loading, Hysteresis Behavior, Structural Engineering."
    sel.Font.Italic = False
    sel.TypeParagraph

    ' Page Break ke Kata Pengantar
    sel.InsertBreak wdPageBreak

    ' --- HALAMAN 6: KATA PENGANTAR ---
    sel.ParagraphFormat.Alignment = wdAlignParagraphCenter
    sel.Font.Bold = True
    sel.Font.Size = 14
    sel.TypeText "KATA PENGANTAR"
    sel.TypeParagraph
    sel.TypeParagraph

    sel.Font.Bold = False
    sel.Font.Size = 12
    sel.ParagraphFormat.Alignment = wdAlignParagraphJustify
    sel.ParagraphFormat.FirstLineIndent = CentimetersToPoints(1)
    sel.TypeText "Puji dan syukur penulis panjatkan ke hadirat Tuhan Yang Maha Esa atas segala rahmat dan karunia-Nya sehingga penyusunan skripsi ini dapat diselesaikan dengan baik. Penyusunan laporan ini ditujukan untuk memenuhi salah satu syarat kelulusan program sarjana."
    sel.TypeParagraph
    sel.TypeText "Penulis menyampaikan terima kasih yang sebesar-besarnya kepada seluruh pihak, dosen pembimbing, serta keluarga yang senantiasa memberikan bimbingan dan dukungan moril maupun materiil."
    sel.TypeParagraph

    ' Page Break ke Daftar Isi
    sel.InsertBreak wdPageBreak

    ' --- HALAMAN 7: DAFTAR ISI, DAFTAR TABEL, DAFTAR GAMBAR ---
    sel.ParagraphFormat.Alignment = wdAlignParagraphCenter
    sel.ParagraphFormat.FirstLineIndent = 0
    sel.Font.Bold = True
    sel.Font.Size = 14
    sel.TypeText "DAFTAR ISI"
    sel.TypeParagraph
    sel.TypeParagraph

    sel.Font.Bold = False
    sel.Font.Size = 12
    sel.ParagraphFormat.Alignment = wdAlignParagraphLeft
    doc.TablesOfContents.Add Range:=sel.Range, RightAlignPageNumbers:=True, _
        UseHeadingStyles:=True, UpperHeadingLevel:=1, LowerHeadingLevel:=3, _
        IncludePageNumbers:=True, AddedStyles:=""
    sel.Collapse wdCollapseEnd
    sel.TypeParagraph

    ' Page Break ke Bab I
    sel.InsertBreak wdPageBreak

    ' --- STRUKTUR BAB I S/D V ---
    SisipStrukturBabLengkap doc, sel

    ' Pasang Counter BAB tersembunyi
    PasangCounterBab

    ' Update semua field nomor dan daftar isi
    doc.Fields.Update

    Application.ScreenUpdating = True

    If Not isRepeatExecution Then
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
    If Not CheckFeatureAccess("Template Cover Skripsi") Then Exit Sub
    If Documents.Count = 0 Then Documents.Add
    CatatMacroTerakhir "BuatCoverSkripsi"

    Application.ScreenUpdating = False
    SisipKontenCover Selection
    Application.ScreenUpdating = True

    If Not isRepeatExecution Then
        MsgBox "Halaman Cover berhasil dibuat!", vbInformation, "Cover Selesai"
    End If
End Sub

Sub BuatHalamanPengesahan()
    If Not CheckFeatureAccess("Template Lembar Pengesahan") Then Exit Sub
    If Documents.Count = 0 Then Documents.Add
    CatatMacroTerakhir "BuatHalamanPengesahan"

    Application.ScreenUpdating = False
    SisipKontenPengesahan Selection
    Application.ScreenUpdating = True

    If Not isRepeatExecution Then
        MsgBox "Lembar Pengesahan berhasil dibuat!", vbInformation, "Pengesahan Selesai"
    End If
End Sub

Sub BuatDaftarIsiOtomatis()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "BuatDaftarIsiOtomatis"

    Dim doc As Document
    Set doc = ActiveDocument
    Dim sel As Selection
    Set sel = Selection

    Application.ScreenUpdating = False

    sel.ParagraphFormat.Alignment = wdAlignParagraphCenter
    sel.Font.Name = "Times New Roman"
    sel.Font.Bold = True
    sel.Font.Size = 14
    sel.TypeText "DAFTAR ISI"
    sel.TypeParagraph
    sel.TypeParagraph

    sel.Font.Bold = False
    sel.Font.Size = 12
    sel.ParagraphFormat.Alignment = wdAlignParagraphLeft
    
    doc.TablesOfContents.Add Range:=sel.Range, RightAlignPageNumbers:=True, _
        UseHeadingStyles:=True, UpperHeadingLevel:=1, LowerHeadingLevel:=3, _
        IncludePageNumbers:=True

    sel.Collapse wdCollapseEnd
    Application.ScreenUpdating = True

    If Not isRepeatExecution Then
        MsgBox "Daftar Isi Otomatis berhasil disisipkan. Tekan F9 atau tombol 'Update Semua' untuk menyegarkan nomor halaman.", vbInformation, "Daftar Isi"
    End If
End Sub

' ==============================================================================
' INTERNAL CONTENT BUILDERS
' ==============================================================================
Private Sub SisipKontenCover(ByVal sel As Selection)
    With sel
        .ParagraphFormat.Alignment = wdAlignParagraphCenter
        .ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
        .ParagraphFormat.FirstLineIndent = 0

        ' 1. Judul Skripsi
        .Font.Name = "Times New Roman"
        .Font.Size = 14
        .Font.Bold = True
        .TypeText "ANALISIS PERILAKU STRUKTUR DAN SAMBUNGAN BAJA" & vbCrLf & _
                  "DENGAN METODE ELEMEN HINGGA BERBASIS TEKNIK"
        .TypeParagraph
        .TypeParagraph

        ' 2. Jenis Karya
        .Font.Size = 12
        .Font.Bold = True
        .TypeText "SKRIPSI"
        .TypeParagraph
        .TypeParagraph

        ' 3. Keterangan Pengajuan
        .Font.Bold = False
        .TypeText "Diajukan sebagai salah satu syarat untuk memperoleh gelar Sarjana Teknik (S.T.)"
        .TypeParagraph
        .TypeParagraph
        .TypeParagraph

        ' 4. Kotak Logo Placeholder
        .Font.Bold = True
        .TypeText "[TEMPAT LOGO INSTANSI / UNIVERSITAS]" & vbCrLf & "(Ukuran Rekomendasi: 5 cm x 5 cm)"
        .TypeParagraph
        .TypeParagraph
        .TypeParagraph

        ' 5. Nama dan NIM Mahasiswa
        .Font.Bold = False
        .TypeText "Disusun oleh:"
        .TypeParagraph
        .Font.Bold = True
        .TypeText "SHEVA RIZQI ALAPTRA"
        .TypeParagraph
        .TypeText "NIM: 21010120140001"
        .TypeParagraph
        .TypeParagraph
        .TypeParagraph

        ' 6. Fakultas dan Universitas
        .Font.Bold = True
        .Font.Size = 13
        .TypeText "DEPARTEMEN TEKNIK SIPIL" & vbCrLf & _
                  "FAKULTAS TEKNIK" & vbCrLf & _
                  "UNIVERSITAS NEGERI INDONESIA" & vbCrLf & _
                  Year(Date)
    End With
End Sub

Private Sub SisipKontenPengesahan(ByVal sel As Selection)
    With sel
        .ParagraphFormat.Alignment = wdAlignParagraphCenter
        .ParagraphFormat.LineSpacingRule = wdLineSpace1pt5
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
        .ParagraphFormat.FirstLineIndent = 0

        .Font.Name = "Times New Roman"
        .Font.Size = 14
        .Font.Bold = True
        .TypeText "HALAMAN PENGESAHAN"
        .TypeParagraph
        .TypeParagraph

        .Font.Size = 12
        .Font.Bold = False
        .ParagraphFormat.Alignment = wdAlignParagraphJustify
        .TypeText "Skripsi dengan judul ""ANALISIS PERILAKU STRUKTUR DAN SAMBUNGAN BAJA DENGAN METODE ELEMEN HINGGA BERBASIS TEKNIK"" yang disusun oleh SHEVA RIZQI ALAPTRA (NIM: 21010120140001), telah dipertahankan di depan Tim Penguji pada tanggal " & Format(Date, "dd mmmm yyyy") & " dan dinyatakan telah memenuhi syarat kelulusan."
        .TypeParagraph
        .TypeParagraph

        ' Tabel Tanda Tangan Pembimbing & Penguji (Tanpa Border)
        Dim tbl As Table
        Set tbl = sel.Document.Tables.Add(Range:=sel.Range, NumRows:=4, NumColumns:=2)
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

        sel.Collapse wdCollapseEnd
        sel.End = tbl.Range.End
        sel.Collapse wdCollapseEnd
    End With
End Sub

Private Sub SisipKontenOrisinalitas(ByVal sel As Selection)
    With sel
        .ParagraphFormat.Alignment = wdAlignParagraphCenter
        .ParagraphFormat.LineSpacingRule = wdLineSpace1pt5
        .ParagraphFormat.FirstLineIndent = 0

        .Font.Name = "Times New Roman"
        .Font.Size = 14
        .Font.Bold = True
        .TypeText "PERNYATAAN KEASLIAN KARYA ILMIAH"
        .TypeParagraph
        .TypeParagraph

        .Font.Size = 12
        .Font.Bold = False
        .ParagraphFormat.Alignment = wdAlignParagraphJustify
        .ParagraphFormat.FirstLineIndent = CentimetersToPoints(1)
        .TypeText "Saya yang bertanda tangan di bawah ini menyatakan dengan sesungguhnya bahwa skripsi ini adalah hasil karya penelitian saya sendiri, dan seluruh sumber yang dikutip maupun dirujuk telah saya nyatakan dengan benar dan dicantumkan dalam daftar pustaka."
        .TypeParagraph
        .TypeText "Apabila di kemudian hari terbukti atau dapat dibuktikan bahwa sebagian atau seluruh bagian dari skripsi ini merupakan hasil plagiasi atau karya orang lain tanpa rujukan resmi, saya bersedia menerima sanksi akademik sesuai dengan peraturan perundang-undangan yang berlaku."
        .TypeParagraph
        .TypeParagraph

        ' Kolom Materai & Tanda Tangan
        .ParagraphFormat.Alignment = wdAlignParagraphRight
        .ParagraphFormat.FirstLineIndent = 0
        .TypeText "Semarang, " & Format(Date, "dd mmmm yyyy") & vbCrLf & vbCrLf & vbCrLf & _
                  "[Materai Rp10.000]" & vbCrLf & vbCrLf & vbCrLf & _
                  "SHEVA RIZQI ALAPTRA" & vbCrLf & _
                  "NIM. 21010120140001"
        .TypeParagraph
    End With
End Sub

Private Sub SisipStrukturBabLengkap(ByVal doc As Document, ByVal sel As Selection)
    ' Format Bab menggunakan fungsi di modStyles
    SisipSatuBab doc, sel, "BAB I", "PENDAHULUAN", Array( _
        "1.1 Latar Belakang Masalah", _
        "1.2 Rumusan Masalah", _
        "1.3 Batasan Masalah", _
        "1.4 Tujuan Penelitian", _
        "1.5 Manfaat Penelitian", _
        "1.6 Sistematika Penulisan")

    sel.InsertBreak wdPageBreak

    SisipSatuBab doc, sel, "BAB II", "TINJAUAN PUSTAKA DAN LANDASAN TEORI", Array( _
        "2.1 Penelitian Terdahulu", _
        "2.2 Perilaku Mekanik Baja Struktural BJ 41", _
        "2.3 Teori Sambungan Baut Mutu Tinggi", _
        "2.4 Pemodelan Elemen Hingga Non-Linier")

    sel.InsertBreak wdPageBreak

    SisipSatuBab doc, sel, "BAB III", "METODOLOGI PENELITIAN", Array( _
        "3.1 Diagram Alir Penelitian", _
        "3.2 Objek dan Parameter Penelitian", _
        "3.3 Prosedur Pengujian dan Simulasi Numerik", _
        "3.4 Validasi Model dan Kalibrasi Parameter")

    sel.InsertBreak wdPageBreak

    SisipSatuBab doc, sel, "BAB IV", "HASIL DAN PEMBAHASAN", Array( _
        "4.1 Hasil Pengujian dan Kurva Histeresis", _
        "4.2 Pembahasan Pola Keruntuhan Sambungan", _
        "4.3 Evaluasi Kapasitas Disipasi Energi", _
        "4.4 Perbandingan Hasil Numerik dan Eksperimental")

    sel.InsertBreak wdPageBreak

    SisipSatuBab doc, sel, "BAB V", "KESIMPULAN DAN SARAN", Array( _
        "5.1 Kesimpulan", _
        "5.2 Saran untuk Penelitian Selanjutnya")

    sel.InsertBreak wdPageBreak

    ' DAFTAR PUSTAKA
    With sel
        .ParagraphFormat.Alignment = wdAlignParagraphCenter
        .Font.Bold = True
        .Font.Size = 14
        .TypeText "DAFTAR PUSTAKA"
        .TypeParagraph
        .TypeParagraph

        .Font.Bold = False
        .Font.Size = 12
        .ParagraphFormat.Alignment = wdAlignParagraphJustify
        .ParagraphFormat.LeftIndent = CentimetersToPoints(1)
        .ParagraphFormat.FirstLineIndent = -CentimetersToPoints(1) ' Hanging indent 1 cm
        .TypeText "Badan Standardisasi Nasional. (2020). SNI 1729:2020 Spesifikasi untuk Bangunan Gedung Baja Struktural. Jakarta: BSN."
        .TypeParagraph
        .TypeText "Salmon, C. G., Johnson, J. E., & Malhas, F. A. (2009). Steel Structures: Design and Behavior (5th ed.). Upper Saddle River: Pearson Prentice Hall."
        .TypeParagraph
    End With
End Sub

Private Sub SisipSatuBab(ByVal doc As Document, ByVal sel As Selection, ByVal kodeBab As String, ByVal judulBab As String, ByVal subBabs As Variant)
    With sel
        ' Judul BAB (Heading 1)
        .Style = doc.Styles(wdStyleHeading1)
        .ParagraphFormat.Alignment = wdAlignParagraphCenter
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 12
        .ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
        .Font.Name = "Times New Roman"
        .Font.Size = 14
        .Font.Bold = True
        .TypeText kodeBab & vbCrLf & judulBab
        .TypeParagraph
        .TypeParagraph

        ' Isi sub-bab
        Dim i As Long
        For i = LBound(subBabs) To UBound(subBabs)
            .Style = doc.Styles(wdStyleHeading2)
            .ParagraphFormat.Alignment = wdAlignParagraphLeft
            .ParagraphFormat.SpaceBefore = 12
            .ParagraphFormat.SpaceAfter = 6
            .ParagraphFormat.LineSpacingRule = wdLineSpace1pt5
            .Font.Name = "Times New Roman"
            .Font.Size = 12
            .Font.Bold = True
            .TypeText CStr(subBabs(i))
            .TypeParagraph

            ' Paragraf isi normal
            .Style = doc.Styles(wdStyleNormal)
            .ParagraphFormat.Alignment = wdAlignParagraphJustify
            .ParagraphFormat.FirstLineIndent = CentimetersToPoints(1)
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .ParagraphFormat.LineSpacingRule = wdLineSpace1pt5
            .Font.Name = "Times New Roman"
            .Font.Size = 12
            .Font.Bold = False
            .TypeText "[Tuliskan penjelasan dan narasi teknis ilmiah untuk bagian " & subBabs(i) & " di sini secara runtut, logis, dan didukung referensi terkini.]"
            .TypeParagraph
        Next i
    End With
End Sub
