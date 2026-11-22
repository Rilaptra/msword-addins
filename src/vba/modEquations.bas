Attribute VB_Name = "modEquations"
Option Explicit

' ==============================================================================
'  ERZYSH EQUATION & LATEX CONVERSION ENGINE
'  High-speed LaTeX parser, bidirectional font toggling (TNR <-> Cambria Math),
'  matrix & piecewise cases formatting, and right-aligned equation numbering.
' ==============================================================================

Private mathDictCache As Object
Private regExCache As Object

' ==============================================================================
' 1. FORMAT EQUATION + AUTO CONVERT LATEX (TNR <-> CAMBRIA MATH)
' ==============================================================================
Sub FormatEquationTNR()
    If Documents.Count = 0 Then Exit Sub
    Dim doc As Document
    Set doc = ActiveDocument

    ' Jika kursor tidak memblok teks dan tidak berada di dalam Equation,
    ' cek apakah paragraf saat ini mengandung kode LaTeX
    If Selection.Type = wdSelectionIP And Selection.OMaths.Count = 0 Then
        If HasLatexDelimiter(Selection.Paragraphs(1).Range.Text) Then
            Selection.Paragraphs(1).Range.Select
        End If
    End If

    ' Jika di dalam blok seleksi terdapat LaTeX mentah, konversi dulu menjadi Equation
    If Selection.End > Selection.Start Then
        If HasLatexDelimiter(Selection.Range.Text) Then
            ConvertLatexInTargetRange doc, Selection.Range
        End If
    End If

    ' Validate if there is at least one Equation in the selection / cursor position
    If Selection.OMaths.Count = 0 Then
        MsgBox "Tidak ada Equation maupun sintaks LaTeX ($...$ / \[...\]) pada blok seleksi / posisi kursor!", vbExclamation, "Warning"
        Exit Sub
    End If

    ' Retrieve previously saved preferences from registry (persists across sessions)
    Dim savedFontMode As String
    Dim savedLayoutMode As String
    savedFontMode = GetSetting("ErzyshVBA", "EquationFormat", "FontMode", "T")
    savedLayoutMode = GetSetting("ErzyshVBA", "EquationFormat", "LayoutMode", "I")

    Dim fontKey As String
    Dim modeKey As String

    If isRepeatExecution Then
        ' Mode Repeat (Ctrl+Shift+R): Langsung pakai setting terakhir tanpa pop-up!
        fontKey = savedFontMode
        modeKey = savedLayoutMode
    Else
        ' Mode Normal: Tampilkan InputBox
        ' 1. Prompt for Font Option (T = Times New Roman, C = Cambria Math / Default, K = Keep/Tetap)
        Dim inputFont As String
        inputFont = InputBox("Format Font Equation:" & vbCrLf & _
                             "T = Times New Roman (Ubah ke Normal Text + TNR)" & vbCrLf & _
                             "C = Cambria Math / Semula (Kembalikan ke Math Text Default)" & vbCrLf & _
                             "K = Keep / Tetap (Jangan ubah font equation)" & vbCrLf & vbCrLf & _
                             "Pilihan saat ini (Enter untuk pakai nilai terakhir):", "Font Equation", savedFontMode)
        If StrPtr(inputFont) = 0 Then Exit Sub ' Cancel pressed

        fontKey = UCase$(Left$(Trim$(inputFont), 1))
        If InStr("TCK", fontKey) = 0 Or Len(fontKey) = 0 Then fontKey = savedFontMode
        SaveSetting "ErzyshVBA", "EquationFormat", "FontMode", fontKey

        ' 2. Prompt for Layout/Mode Option (I = Inline + Hapus Enter, D = Display, K = Keep/Sesuai Tipe LaTeX)
        Dim inputMode As String
        inputMode = InputBox("Mode Posisi Equation:" & vbCrLf & _
                             "I = Inline (Menyatu ke kalimat & hapus Enter sebelum/sesudah)" & vbCrLf & _
                             "D = Display (Berdiri sendiri di tengah baris)" & vbCrLf & _
                             "K = Keep / Otomatis sesuai delimiter ($ = Inline, $$ = Display)" & vbCrLf & vbCrLf & _
                             "Pilihan saat ini (Enter untuk pakai nilai terakhir):", "Mode Equation", savedLayoutMode)
        If StrPtr(inputMode) = 0 Then Exit Sub ' Cancel pressed

        modeKey = UCase$(Left$(Trim$(inputMode), 1))
        If InStr("IDK", modeKey) = 0 Or Len(modeKey) = 0 Then modeKey = savedLayoutMode
        SaveSetting "ErzyshVBA", "EquationFormat", "LayoutMode", modeKey
    End If

    ' Catat sebagai macro terakhir yang dijalankan
    CatatMacroTerakhir "FormatEquationTNR"

    Dim savedRange As Range
    Set savedRange = Selection.Range

    Dim savedStart As Long
    savedStart = savedRange.Start

    Dim isSinglePara As Boolean
    isSinglePara = (Selection.Paragraphs.Count = 1)

    ' Collect all OMath objects in Selection first
    Dim eqList As New Collection
    Dim eq As OMath
    For Each eq In Selection.OMaths
        eqList.Add eq
    Next eq

    Application.ScreenUpdating = False

    Dim i As Long
    Dim scanPos As Long
    Dim ch As String
    Dim nextChar As String
    Dim prevChar As String

    For i = 1 To eqList.Count
        Set eq = eqList(i)

        ' A. Apply Font Option ("T" = TNR Normal Text, "C" = Revert to Default Math Text)
        ApplyEquationFont eq, doc, fontKey

        ' B. Apply Layout / Position Mode Option
        Select Case modeKey
            Case "D"
                ' Set to Display mode (centered on its own line)
                eq.Type = wdOMathDisplay

            Case "I"
                ' Set to Inline mode and merge Enter before & after the equation
                eq.Type = wdOMathInline

                ' 1) Check and remove Enter (vbCr / Shift+Enter) AFTER the equation
                scanPos = eq.Range.End
                Do While scanPos < doc.Content.End - 1
                    ch = doc.Range(scanPos, scanPos + 1).Text
                    If ch = " " Or ch = vbTab Or ch = Chr$(160) Then
                        scanPos = scanPos + 1
                    Else
                        Exit Do
                    End If
                Loop

                If scanPos < doc.Content.End - 1 Then
                    ch = doc.Range(scanPos, scanPos + 1).Text
                    If ch = vbCr Or ch = Chr$(11) Then
                        ' Remove trailing spaces before the break
                        If scanPos > eq.Range.End Then
                            doc.Range(eq.Range.End, scanPos).Delete
                        End If

                        ' Remove leading spaces on the next line
                        Do While eq.Range.End + 1 < doc.Content.End - 1
                            ch = doc.Range(eq.Range.End + 1, eq.Range.End + 2).Text
                            If ch = " " Or ch = vbTab Or ch = Chr$(160) Then
                                doc.Range(eq.Range.End + 1, eq.Range.End + 2).Delete
                            Else
                                Exit Do
                            End If
                        Loop

                        ' Inspect the first character of the next line for smart spacing
                        nextChar = ""
                        If eq.Range.End + 1 < doc.Content.End Then
                            nextChar = doc.Range(eq.Range.End + 1, eq.Range.End + 2).Text
                        End If

                        ' Insert space at the start of next line unless followed by closing bracket/punctuation
                        If Len(nextChar) > 0 And InStr(")]}.,;:!?" & vbCr & Chr$(11), nextChar) = 0 Then
                            doc.Range(eq.Range.End + 1, eq.Range.End + 1).InsertBefore " "
                        End If

                        ' Delete the Enter (paragraph/line break) after the equation
                        doc.Range(eq.Range.End, eq.Range.End + 1).Delete
                        If eq.Range.End < doc.Content.End Then
                            If doc.Range(eq.Range.End, eq.Range.End + 1).Text = vbCr Then
                                doc.Range(eq.Range.End + 1, eq.Range.End + 1).Select
                                Selection.TypeBackspace
                            End If
                        End If
                    End If
                End If

                ' 2) Check and remove Enter (vbCr / Shift+Enter) BEFORE the equation
                scanPos = eq.Range.Start
                Do While scanPos > 0
                    ch = doc.Range(scanPos - 1, scanPos).Text
                    If ch = " " Or ch = vbTab Or ch = Chr$(160) Then
                        scanPos = scanPos - 1
                    Else
                        Exit Do
                    End If
                Loop

                If scanPos > 0 Then
                    ch = doc.Range(scanPos - 1, scanPos).Text
                    If ch = vbCr Or ch = Chr$(11) Then
                        ' Delete the break before eq if it is within the selection or in single-equation mode
                        If (scanPos - 1 >= savedStart) Or isSinglePara Then
                            ' Remove leading spaces before eq on its line
                            If scanPos < eq.Range.Start Then
                                doc.Range(scanPos, eq.Range.Start).Delete
                            End If

                            ' Remove trailing spaces at the end of the previous line
                            Do While eq.Range.Start > 1
                                ch = doc.Range(eq.Range.Start - 2, eq.Range.Start - 1).Text
                                If ch = " " Or ch = vbTab Or ch = Chr$(160) Then
                                    doc.Range(eq.Range.Start - 2, eq.Range.Start - 1).Delete
                                Else
                                    Exit Do
                                End If
                            Loop

                            ' Inspect the last character of the previous line for smart spacing
                            prevChar = ""
                            If eq.Range.Start > 1 Then
                                prevChar = doc.Range(eq.Range.Start - 2, eq.Range.Start - 1).Text
                            End If

                            ' Insert space at the end of previous line unless preceded by opening bracket
                            If Len(prevChar) > 0 And InStr("([{" & vbCr & Chr$(11), prevChar) = 0 Then
                                doc.Range(eq.Range.Start - 1, eq.Range.Start - 1).InsertBefore " "
                            End If

                            ' Delete the Enter (paragraph/line break) before the equation
                            doc.Range(eq.Range.Start - 1, eq.Range.Start).Delete
                            If eq.Range.Start > 0 Then
                                If doc.Range(eq.Range.Start - 1, eq.Range.Start).Text = vbCr Then
                                    doc.Range(eq.Range.Start, eq.Range.Start).Select
                                    Selection.TypeBackspace
                                End If
                            End If
                        End If
                    End If
                End If

                ' Re-ensure Inline mode after merging paragraphs
                eq.Type = wdOMathInline

            ' Case "K": Do not modify Inline/Display state or line breaks
        End Select

        ' C. Re-verify Font after mode/paragraph change so Word doesn't override it
        ApplyEquationFont eq, doc, fontKey
    Next i

    ' Restore selection range
    savedRange.Select

    Application.ScreenUpdating = True
End Sub

Public Sub ApplyEquationFont(ByVal eq As OMath, ByVal doc As Document, ByVal fontKey As String)
    Dim defaultMathFont As String
    
    Select Case fontKey
        Case "T"
            ' Ubah ke Normal Text + paksa Times New Roman
            eq.ConvertToNormalText
            With eq.Range.Font
                .Name = "Times New Roman"
                .NameAscii = "Times New Roman"
                .NameOther = "Times New Roman"
                .NameBi = "Times New Roman"
            End With
            
        Case "C"
            ' Kembalikan ke Math Text standar Word + Font Default Equation (Cambria Math)
            defaultMathFont = doc.OMathFontName
            If Len(Trim$(defaultMathFont)) = 0 Then defaultMathFont = "Cambria Math"
            
            eq.ConvertToMathText
            With eq.Range.Font
                .Name = defaultMathFont
                .NameAscii = defaultMathFont
                .NameOther = defaultMathFont
                .NameBi = defaultMathFont
            End With
            
        ' Case "K": Jangan ubah sifat maupun jenis font
    End Select
End Sub

' ==============================================================================
' 2. KONVERSI INSTAN LATEX MARKDOWN KE EQUATION
' ==============================================================================
Sub ConvertLatexMarkdown()
    If Documents.Count = 0 Then Exit Sub
    Dim doc As Document
    Set doc = ActiveDocument
    
    Dim targetRng As Range
    
    If Selection.Type <> wdSelectionIP And Selection.End > Selection.Start Then
        Set targetRng = Selection.Range
        If Not HasLatexDelimiter(targetRng.Text) Then
            If Not isSilentExecution Then
                MsgBox "Tidak ditemukan delimiter LaTeX ($...$, $$...$$, \(...\), \[...\]) pada teks yang diblok!", vbExclamation, "Info"
            End If
            Exit Sub
        End If
    Else
        ' Cek paragraf tempat kursor berada terlebih dahulu
        If HasLatexDelimiter(Selection.Paragraphs(1).Range.Text) Then
            Set targetRng = Selection.Paragraphs(1).Range
        ElseIf HasLatexDelimiter(doc.Content.Text) Then
            If isRepeatExecution Or isSilentExecution Then
                Set targetRng = doc.Content
            ElseIf MsgBox("Tidak ada teks yang diblok." & vbCrLf & _
                      "Konversi seluruh LaTeX Markdown di dokumen ini?", _
                      vbQuestion + vbYesNo, "Konversi Seluruh Dokumen") = vbYes Then
                Set targetRng = doc.Content
            Else
                Exit Sub
            End If
        Else
            If Not isSilentExecution Then
                MsgBox "Tidak ditemukan delimiter LaTeX ($...$, $$...$$, \(...\), \[...\]) di dokumen ini!", vbExclamation, "Info"
            End If
            Exit Sub
        End If
    End If
    
    ' Catat sebagai macro terakhir yang dijalankan
    CatatMacroTerakhir "ConvertLatexMarkdown"
    
    ConvertLatexInTargetRange doc, targetRng
End Sub

Public Function HasLatexDelimiter(ByVal txt As String) As Boolean
    Dim dCount As Long
    dCount = Len(txt) - Len(Replace(txt, "$", ""))
    HasLatexDelimiter = (dCount >= 2 Or InStr(txt, "\[") > 0 Or InStr(txt, "\(") > 0)
End Function

Public Sub ConvertLatexInTargetRange(ByVal doc As Document, ByVal targetRng As Range)
    Dim startPosLimit As Long
    Dim endLimitRng As Range
    Dim rangeText As String
    Dim dollarCount As Long
    Dim origPagination As Boolean
    Dim undoRec As UndoRecord
    
    rangeText = targetRng.Text
    dollarCount = Len(rangeText) - Len(Replace(rangeText, "$", ""))
    If dollarCount < 2 And InStr(rangeText, "\[") = 0 And InStr(rangeText, "\(") = 0 Then Exit Sub
    
    ' Upgrade jika dokumen masih berformat .doc lama
    If doc.CompatibilityMode < 14 Then
        On Error Resume Next
        doc.Convert
        On Error GoTo 0
    End If
    
    startPosLimit = targetRng.Start
    Set endLimitRng = doc.Range(targetRng.End, targetRng.End)
    
    Application.ScreenUpdating = False
    origPagination = Options.Pagination
    Options.Pagination = False
    
    Set undoRec = Application.UndoRecord
    If Not undoRec.IsRecordingCustomRecord Then
        undoRec.StartCustomRecord "Konversi LaTeX ke Equation"
    End If
    
    On Error GoTo CleanUp
    InitCaches
    
    ' 1. Proses \[ ... \] (Mendukung multi-baris, Display jika sendirian di paragraf)
    If InStr(rangeText, "\[") > 0 And InStr(rangeText, "\]") > 0 Then
        ProcessLatexInRange doc, startPosLimit, endLimitRng, "\[", "\]", False, True
    End If
    
    ' 2. Proses \( ... \) (Selalu Inline)
    If InStr(rangeText, "\(") > 0 And InStr(rangeText, "\)") > 0 Then
        ProcessLatexInRange doc, startPosLimit, endLimitRng, "\(", "\)", True, True
    End If
    
    ' 3. Proses $$ ... $$ (Mendukung multi-baris, Display jika sendirian di paragraf)
    If dollarCount >= 4 And InStr(rangeText, "$$") > 0 Then
        ProcessLatexInRange doc, startPosLimit, endLimitRng, "$$", "$$", False, True
    End If
    
    ' 4. Proses $ ... $ (Selalu Inline, 1 baris)
    If dollarCount >= 2 Then
        If startPosLimit < endLimitRng.Start Then
            If InStr(doc.Range(startPosLimit, endLimitRng.Start).Text, "$") > 0 Then
                ProcessLatexInRange doc, startPosLimit, endLimitRng, "$", "$", True, False
            End If
        End If
    End If
    
    ' Seleksi kembali rentang hasil konversi
    If startPosLimit <= endLimitRng.Start Then
        doc.Range(startPosLimit, endLimitRng.Start).Select
    End If

CleanUp:
    If undoRec.IsRecordingCustomRecord Then
        undoRec.EndCustomRecord
    End If
    Options.Pagination = origPagination
    Application.ScreenUpdating = True
End Sub

Private Sub InitCaches()
    If mathDictCache Is Nothing Then
        Set mathDictCache = CreateObject("Scripting.Dictionary")
        On Error Resume Next
        Dim entry As OMathAutoCorrectEntry
        For Each entry In Application.OMathAutoCorrect.Entries
            If Not mathDictCache.exists(entry.Name) Then
                mathDictCache.Add entry.Name, entry.Value
            End If
        Next entry
        On Error GoTo 0

        ' Built-in fallback mappings for standard LaTeX commands
        AddDictIfMissing "\times", ChrW(215)
        AddDictIfMissing "\cdot", ChrW(183)
        AddDictIfMissing "\div", ChrW(247)
        AddDictIfMissing "\pm", ChrW(177)
        AddDictIfMissing "\mp", ChrW(8723)
        AddDictIfMissing "\le", ChrW(8804)
        AddDictIfMissing "\leq", ChrW(8804)
        AddDictIfMissing "\ge", ChrW(8805)
        AddDictIfMissing "\geq", ChrW(8805)
        AddDictIfMissing "\ne", ChrW(8800)
        AddDictIfMissing "\neq", ChrW(8800)
        AddDictIfMissing "\approx", ChrW(8776)
        AddDictIfMissing "\equiv", ChrW(8801)
        AddDictIfMissing "\sim", ChrW(8764)
        AddDictIfMissing "\partial", ChrW(8706)
        AddDictIfMissing "\nabla", ChrW(8711)
        AddDictIfMissing "\infty", ChrW(8734)
        AddDictIfMissing "\alpha", ChrW(945)
        AddDictIfMissing "\beta", ChrW(946)
        AddDictIfMissing "\gamma", ChrW(947)
        AddDictIfMissing "\delta", ChrW(948)
        AddDictIfMissing "\epsilon", ChrW(949)
        AddDictIfMissing "\theta", ChrW(952)
        AddDictIfMissing "\lambda", ChrW(955)
        AddDictIfMissing "\mu", ChrW(956)
        AddDictIfMissing "\pi", ChrW(960)
        AddDictIfMissing "\rho", ChrW(961)
        AddDictIfMissing "\sigma", ChrW(963)
        AddDictIfMissing "\tau", ChrW(964)
        AddDictIfMissing "\phi", ChrW(966)
        AddDictIfMissing "\omega", ChrW(969)
        AddDictIfMissing "\Delta", ChrW(916)
        AddDictIfMissing "\Sigma", ChrW(931)
        AddDictIfMissing "\Omega", ChrW(937)
    End If
    
    If regExCache Is Nothing Then
        Set regExCache = CreateObject("VBScript.RegExp")
        regExCache.Global = True
    End If
End Sub

Private Sub AddDictIfMissing(ByVal k As String, ByVal v As String)
    If Not mathDictCache.exists(k) Then
        mathDictCache.Add k, v
    End If
End Sub

Private Sub ProcessLatexInRange(ByVal doc As Document, ByVal startPosLimit As Long, ByRef endLimitRng As Range, ByVal openDelim As String, ByVal closeDelim As String, ByVal forceInline As Boolean, ByVal allowMultiline As Boolean)
    Dim searchRng As Range
    Dim endRng As Range
    Dim eqRng As Range
    Dim startPos As Long, innerStart As Long
    Dim rawLatex As String, cleanLinear As String
    Dim isSoloInParagraph As Boolean
    Dim paraText As String
    Dim isValidBlock As Boolean
    Dim loopGuard As Long
    
    Do While True
        loopGuard = loopGuard + 1
        If loopGuard > 1000 Then Exit Do ' Safety breaker
        
        If startPosLimit >= endLimitRng.Start Then Exit Do
        Set searchRng = doc.Range(startPosLimit, endLimitRng.Start)
        
        With searchRng.Find
            .ClearFormatting
            .Text = openDelim
            .Forward = True
            .Wrap = wdFindStop
            .MatchCase = False
            .MatchWildcards = False
            If Not .Execute Then Exit Do
        End With
        
        If searchRng.End > endLimitRng.Start Then Exit Do
        startPos = searchRng.Start
        innerStart = searchRng.End
        If innerStart >= endLimitRng.Start Then Exit Do
        
        Set endRng = doc.Range(innerStart, endLimitRng.Start)
        With endRng.Find
            .ClearFormatting
            .Text = closeDelim
            .Forward = True
            .Wrap = wdFindStop
            .MatchWildcards = False
            If Not .Execute Then Exit Do
        End With
        
        If endRng.End > endLimitRng.Start Then Exit Do
        rawLatex = doc.Range(innerStart, endRng.Start).Text
        
        If allowMultiline Then
            isValidBlock = (Len(Trim$(Replace(Replace(rawLatex, vbCr, ""), vbLf, ""))) > 0)
        Else
            isValidBlock = (Len(Trim$(rawLatex)) > 0 And InStr(rawLatex, vbCr) = 0)
        End If
        
        Set eqRng = doc.Range(startPos, endRng.End)
        
        If isValidBlock And eqRng.OMaths.Count = 0 Then
            cleanLinear = LatexToLinearFast(rawLatex)
            eqRng.Text = cleanLinear
            
            If Not forceInline Then
                paraText = eqRng.Paragraphs(1).Range.Text
                paraText = Replace(paraText, vbCr, "")
                paraText = Replace(paraText, vbLf, "")
                paraText = Replace(paraText, Chr(7), "")
                isSoloInParagraph = (Len(Trim$(paraText)) = Len(Trim$(cleanLinear)))
            End If
            
            On Error Resume Next
            eqRng.Select
            Set eqRng = Selection.OMaths.Add(Selection.Range)
            
            If Err.Number = 0 And Selection.OMaths.Count > 0 Then
                Selection.OMaths.BuildUp
                
                If forceInline Or Not isSoloInParagraph Then
                    Selection.OMaths(1).Type = wdOMathInline
                Else
                    Selection.OMaths(1).Type = wdOMathDisplay
                End If
                
                Set eqRng = Selection.OMaths(1).Range
            End If
            Err.Clear
            On Error GoTo 0
            
            startPosLimit = eqRng.End
        Else
            startPosLimit = innerStart
        End If
    Loop
End Sub

Public Function LatexToLinearFast(ByVal tex As String) As String
    Const LBRACE_TOKEN As String = "__LBRACE__"
    Const RBRACE_TOKEN As String = "__RBRACE__"

    Dim prevTex As String
    Dim pass As Long

    InitCaches

    ' 1. Bersihkan line break
    If InStr(tex, vbCr) > 0 Or InStr(tex, vbLf) > 0 Then
        tex = Replace(tex, vbCrLf, " ")
        tex = Replace(tex, vbCr, " ")
        tex = Replace(tex, vbLf, " ")
    End If
    tex = Trim$(tex)
    
    If InStr(tex, "\") > 0 Then
        ' 2. Lindungi kurung kurawal literal \{ dan \}
        If InStr(tex, "\{") > 0 Then tex = Replace(tex, "\{", LBRACE_TOKEN)
        If InStr(tex, "\}") > 0 Then tex = Replace(tex, "\}", RBRACE_TOKEN)

        ' 3. Normalisasi perintah umum LaTeX
        tex = Replace(tex, "\left.", "")
        tex = Replace(tex, "\right.", "")
        tex = Replace(tex, "\left", "")
        tex = Replace(tex, "\right", "")
        tex = Replace(tex, "\dfrac", "\frac")
        tex = Replace(tex, "\tfrac", "\frac")

        ' Perintah spasi LaTeX
        tex = Replace(tex, "\qquad", "  ")
        tex = Replace(tex, "\quad", " ")
        tex = Replace(tex, "\,", " ")
        tex = Replace(tex, "\;", " ")
        tex = Replace(tex, "\:", " ")
        tex = Replace(tex, "\!", "")
        
        ' 4. Matrices and Piecewise Cases support
        If InStr(tex, "\begin{matrix}") > 0 Then
            tex = Replace(tex, "\begin{matrix}", "\matrix(")
            tex = Replace(tex, "\end{matrix}", ")")
            tex = Replace(tex, "\\", "@")
        End If
        If InStr(tex, "\begin{pmatrix}") > 0 Then
            tex = Replace(tex, "\begin{pmatrix}", "(\matrix(")
            tex = Replace(tex, "\end{pmatrix}", "))")
            tex = Replace(tex, "\\", "@")
        End If
        If InStr(tex, "\begin{bmatrix}") > 0 Then
            tex = Replace(tex, "\begin{bmatrix}", "[\matrix(")
            tex = Replace(tex, "\end{bmatrix}", ")]")
            tex = Replace(tex, "\\", "@")
        End If
        If InStr(tex, "\begin{cases}") > 0 Then
            tex = Replace(tex, "\begin{cases}", LBRACE_TOKEN & "\eqarray(")
            tex = Replace(tex, "\end{cases}", ")" & ChrW(&H2524))
            tex = Replace(tex, "\\", "@")
        End If
        
        ' 5. Konversi struktur bersarang dari dalam ke luar (inside-out)
        If InStr(tex, "{") > 0 Then
            For pass = 1 To 15
                prevTex = tex

                ' Teks tegak: \text{...}, \mathrm{...}, \textbf{...}, \operatorname{...}
                If InStr(tex, "\text") > 0 Or InStr(tex, "\mathrm") > 0 Or InStr(tex, "\operatorname") > 0 Then
                    regExCache.Pattern = "\\(?:text|mathrm|textbf|operatorname)\{([^{}]*)\}"
                    tex = regExCache.Replace(tex, """$1""")
                End If

                ' Akar pangkat-n & akar kuadrat: \sqrt[n]{x} -> \sqrt(n&x), \sqrt{x} -> \sqrt(x)
                If InStr(tex, "\sqrt") > 0 Then
                    regExCache.Pattern = "\\sqrt\[([^\[\]]*)\]\{([^{}]*)\}"
                    tex = regExCache.Replace(tex, "\sqrt($1&$2)")

                    regExCache.Pattern = "\\sqrt\{([^{}]*)\}"
                    tex = regExCache.Replace(tex, "\sqrt($1)")
                End If

                ' Pecahan: \frac{a}{b} -> (a)/(b)
                If InStr(tex, "\frac") > 0 Then
                    regExCache.Pattern = "\\frac\{([^{}]*)\}\{([^{}]*)\}"
                    tex = regExCache.Replace(tex, "($1)/($2)")
                End If

                ' Subscript & Superscript: x_{ab} -> x_(ab), x^{2n} -> x^(2n)
                regExCache.Pattern = "([_\^])\{([^{}]*)\}"
                tex = regExCache.Replace(tex, "$1($2)")

                ' Accents: \bar{x}, \hat{x}, \vec{x}
                If InStr(tex, "\bar") > 0 Then
                    regExCache.Pattern = "\\bar\{([^{}]*)\}"
                    tex = regExCache.Replace(tex, "($1\bar)")
                End If
                If InStr(tex, "\hat") > 0 Then
                    regExCache.Pattern = "\\hat\{([^{}]*)\}"
                    tex = regExCache.Replace(tex, "($1\hat)")
                End If
                If InStr(tex, "\vec") > 0 Then
                    regExCache.Pattern = "\\vec\{([^{}]*)\}"
                    tex = regExCache.Replace(tex, "($1\vec)")
                End If

                If tex = prevTex Then Exit For
            Next pass
        End If
        
        ' 6. Direct math symbol replacement
        regExCache.Pattern = "\\[a-zA-Z]+"
        Dim matches As Object
        Dim i As Long
        Dim cmd As String
        
        Set matches = regExCache.Execute(tex)
        For i = matches.Count - 1 To 0 Step -1
            cmd = matches(i).Value
            If mathDictCache.exists(cmd) Then
                tex = Left$(tex, matches(i).FirstIndex) & _
                      mathDictCache(cmd) & _
                      Mid$(tex, matches(i).FirstIndex + matches(i).Length + 1)
            End If
        Next i
    End If
    
    ' 7. Sisa kurung kurawal grouping diubah ke kurung biasa
    If InStr(tex, "{") > 0 Then
        tex = Replace(tex, "{", "(")
        tex = Replace(tex, "}", ")")
    End If

    ' 8. Kembalikan kurung kurawal literal \{ dan \}
    If InStr(tex, LBRACE_TOKEN) > 0 Then tex = Replace(tex, LBRACE_TOKEN, "{")
    If InStr(tex, RBRACE_TOKEN) > 0 Then tex = Replace(tex, RBRACE_TOKEN, "}")
    
    LatexToLinearFast = tex
End Function

' ==============================================================================
' 3. NOMORI PERSAMAAN TEPI KANAN (DISPLAY MODE + TAB ALIGN)
' ==============================================================================
Sub NomoriPersamaanTepiKanan()
    If Documents.Count = 0 Then Exit Sub
    If Selection.OMaths.Count = 0 Then
        MsgBox "Kursor harus berada di dalam Equation!", vbExclamation, "Nomori Persamaan"
        Exit Sub
    End If

    CatatMacroTerakhir "NomoriPersamaanTepiKanan"

    Dim eq As OMath
    Set eq = Selection.OMaths(1)
    
    ' Pastikan Display mode
    eq.Type = wdOMathDisplay
    
    Dim doc As Document
    Set doc = ActiveDocument
    
    ' Dapatkan batas margin kanan halaman
    Dim rightMarginPt As Single
    rightMarginPt = doc.PageSetup.PageWidth - doc.PageSetup.RightMargin - doc.PageSetup.LeftMargin
    
    ' Atur tab stop kanan di tepi batas margin
    Dim para As Paragraph
    Set para = eq.Range.Paragraphs(1)
    para.TabStops.ClearAll
    para.TabStops.Add Position:=rightMarginPt, Alignment:=wdAlignTabRight, Leader:=wdTabLeaderSpaces
    
    ' Sisipkan nomor persamaan jika belum ada tab di paragraf
    If InStr(para.Range.Text, vbTab) = 0 Then
        Dim pRng As Range
        Set pRng = para.Range
        ' Exclude the trailing vbCr so number stays on the same line
        pRng.MoveEnd wdCharacter, -1
        pRng.Collapse wdCollapseEnd
        
        pRng.InsertAfter vbTab & "("
        pRng.Collapse wdCollapseEnd
        doc.Fields.Add pRng, wdFieldEmpty, "SEQ Bab \c", False
        
        Set pRng = para.Range
        pRng.MoveEnd wdCharacter, -1
        pRng.Collapse wdCollapseEnd
        pRng.InsertAfter "."
        pRng.Collapse wdCollapseEnd
        doc.Fields.Add pRng, wdFieldEmpty, "SEQ Persamaan \s 1", False
        
        Set pRng = para.Range
        pRng.MoveEnd wdCharacter, -1
        pRng.Collapse wdCollapseEnd
        pRng.InsertAfter ")"
    End If
    
    eq.BuildUp
    If Not isRepeatExecution Then
        MsgBox "Penomoran persamaan di tepi kanan baris berhasil dipasang.", vbInformation, "Nomor Persamaan"
    End If
End Sub
