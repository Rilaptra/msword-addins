Attribute VB_Name = "modEquations"
Option Explicit

' ==============================================================================
'  ERZYSH EQUATION & LATEX CONVERSION ENGINE
'  High-speed LaTeX parser, bidirectional font toggling (TNR <-> Cambria Math),
'  matrix & piecewise cases formatting, and right-aligned equation numbering.
' ==============================================================================

Private mathDictCache As Object
Private rxTextCmd As Object
Private rxSqrtN As Object
Private rxSqrt As Object
Private rxFrac As Object
Private rxSubSup As Object
Private rxBar As Object
Private rxHat As Object
Private rxVec As Object
Private rxBraces As Object
Private rxLatexCmd As Object
Private mRelOps As String
Private mBinOps As String
Private mUnarySignOps As String
Private mUnaryPrevChars As String

' ==============================================================================
' 1. FORMAT EQUATION + AUTO CONVERT LATEX (TNR <-> CAMBRIA MATH)
' ==============================================================================
Sub FormatEquationTNR()
    If Documents.Count = 0 Then Exit Sub
    Dim doc As Document
    Set doc = ActiveDocument

    Dim targetRng As Range
    ' Jika kursor tidak memblok teks dan tidak berada di dalam Equation,
    ' cek apakah paragraf saat ini mengandung kode LaTeX
    If Selection.Type = wdSelectionIP And Selection.OMaths.Count = 0 Then
        If HasLatexDelimiter(Selection.Paragraphs(1).Range.Text) Then
            Set targetRng = Selection.Paragraphs(1).Range
        Else
            Set targetRng = Selection.Range
        End If
    Else
        Set targetRng = Selection.Range
    End If

    ' Jika di dalam blok seleksi terdapat LaTeX mentah, konversi dulu menjadi Equation
    Dim ownUndo As Boolean
    Dim fastStarted As Boolean
    ownUndo = BeginUndoGroup("Format Equation")
    On Error GoTo CleanUpEq

    If targetRng.End > targetRng.Start Then
        If HasLatexDelimiter(targetRng.Text) Then
            ConvertLatexInTargetRange doc, targetRng
            Set targetRng = Selection.Range
        End If
    End If

    ' Validate if there is at least one Equation in the selection / cursor position
    If targetRng.OMaths.Count = 0 Then
        If Not isSilentExecution Then
            MsgBox "Tidak ada Equation maupun sintaks LaTeX ($...$ / \[...\]) pada blok seleksi / posisi kursor!", vbExclamation, "Warning"
        End If
        GoTo CleanUpEq
    End If

    ' Retrieve previously saved preferences from cached settings
    Dim savedFontMode As String
    Dim savedLayoutMode As String
    savedFontMode = GetSettingCached("EquationFormat", "FontMode", "T")
    savedLayoutMode = GetSettingCached("EquationFormat", "LayoutMode", "I")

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
        If StrPtr(inputFont) = 0 Then GoTo CleanUpEq ' Cancel pressed

        fontKey = UCase$(Left$(Trim$(inputFont), 1))
        If InStr("TCK", fontKey) = 0 Or Len(fontKey) = 0 Then fontKey = savedFontMode
        SaveSettingCached "EquationFormat", "FontMode", fontKey

        ' 2. Prompt for Layout/Mode Option (I = Inline + Hapus Enter, D = Display, K = Keep/Sesuai Tipe LaTeX)
        Dim inputMode As String
        inputMode = InputBox("Mode Posisi Equation:" & vbCrLf & _
                             "I = Inline (Menyatu ke kalimat & hapus Enter sebelum/sesudah)" & vbCrLf & _
                             "D = Display (Berdiri sendiri di tengah baris)" & vbCrLf & _
                             "K = Keep / Otomatis sesuai delimiter ($ = Inline, $$ = Display)" & vbCrLf & vbCrLf & _
                             "Pilihan saat ini (Enter untuk pakai nilai terakhir):", "Mode Equation", savedLayoutMode)
        If StrPtr(inputMode) = 0 Then GoTo CleanUpEq ' Cancel pressed

        modeKey = UCase$(Left$(Trim$(inputMode), 1))
        If InStr("IDK", modeKey) = 0 Or Len(modeKey) = 0 Then modeKey = savedLayoutMode
        SaveSettingCached "EquationFormat", "LayoutMode", modeKey
    End If

    ' Catat sebagai macro terakhir yang dijalankan
    CatatMacroTerakhir "FormatEquationTNR"

    Dim savedRange As Range
    Set savedRange = targetRng.Duplicate

    Dim savedStart As Long
    savedStart = savedRange.Start

    Dim isSinglePara As Boolean
    isSinglePara = (targetRng.Paragraphs.Count = 1)

    ' Collect all OMath objects in target range first
    Dim eqList As New Collection
    Dim eq As OMath
    For Each eq In targetRng.OMaths
        eqList.Add eq
    Next eq

    BeginFastMode True, "Memformat " & eqList.Count & " equation..."
    fastStarted = True

    Dim i As Long
    Dim scanPos As Long
    Dim ch As String
    Dim nextChar As String
    Dim prevChar As String

    For i = 1 To eqList.Count
        Set eq = eqList(i)
        If (i And 7) = 0 Then
            UpdateFastStatus "Memformat equation " & i & "/" & eqList.Count & "..."
        End If

        ' A. Apply Layout / Position Mode Option first so font isn't overridden
        Select Case modeKey
            Case "D"
                ' Set to Display mode (centered on its own line)
                If eq.Type <> wdOMathDisplay Then eq.Type = wdOMathDisplay

            Case "I"
                ' Set to Inline mode and merge Enter before & after the equation
                If eq.Type <> wdOMathInline Then eq.Type = wdOMathInline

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
                        End If
                    End If
                End If

                ' Re-ensure Inline mode after merging paragraphs
                If eq.Type <> wdOMathInline Then eq.Type = wdOMathInline

            ' Case "K": Do not modify Inline/Display state or line breaks
        End Select

        ' B. Apply Font Option ("T" = TNR Normal Text, "C" = Revert to Default Math Text)
        ApplyEquationFont eq, doc, fontKey
    Next i

    ' Restore selection range
    savedRange.Select

CleanUpEq:
    On Error Resume Next
    If fastStarted Then EndFastMode
    EndUndoGroup ownUndo
End Sub

Public Sub ApplyEquationFont(ByVal eq As OMath, ByVal doc As Document, ByVal fontKey As String)
    Dim defaultMathFont As String
    
    Select Case fontKey
        Case "T"
            ' Bersihkan spasi TNR sebelumnya agar idempoten, ubah ke Normal Text, lalu tambah spasi operator
            RemoveTnrEquationSpaces eq, doc
            eq.ConvertToNormalText
            ApplyTnrEquationSpaces eq, doc
            With eq.Range.Font
                .Name = "Times New Roman"
                .NameAscii = "Times New Roman"
                .NameOther = "Times New Roman"
                .NameBi = "Times New Roman"
            End With
            
        Case "C"
            ' Hapus seluruh spasi operator TNR agar kembali persis ke Cambria Math default tanpa tambahan apapun
            RemoveTnrEquationSpaces eq, doc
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

Private Sub RemoveTnrEquationSpaces(ByVal eq As OMath, ByVal doc As Document)
    On Error Resume Next
    Dim spRel As String, spBin As String
    spRel = ChrW(&H2005)
    spBin = ChrW(&H2009)

    Dim eqStart As Long, eqEnd As Long
    Dim eqText As String
    eqStart = eq.Range.Start
    eqEnd = eq.Range.End
    eqText = eq.Range.Text

    If InStr(1, eqText, spRel, vbBinaryCompare) = 0 And InStr(1, eqText, spBin, vbBinaryCompare) = 0 Then
        On Error GoTo 0
        Exit Sub
    End If

    Dim p As Long, k As Long
    Dim ch As String
    If Len(eqText) = (eqEnd - eqStart) Then
        For k = Len(eqText) To 1 Step -1
            ch = Mid$(eqText, k, 1)
            If ch = spRel Or ch = spBin Then
                p = eqStart + k - 1
                doc.Range(p, p + 1).Delete
            End If
        Next k
    Else
        For p = eqEnd - 1 To eqStart Step -1
            ch = doc.Range(p, p + 1).Text
            If ch = spRel Or ch = spBin Then
                doc.Range(p, p + 1).Delete
            End If
        Next p
    End If
    On Error GoTo 0
End Sub

Private Sub CollectMathArgStarts(ByVal fns As OMathFunctions, ByVal argStarts As Object)
    On Error Resume Next
    Dim fi As Long, ai As Long
    Dim fn As OMathFunction
    Dim arg As OMath
    For fi = 1 To fns.Count
        Set fn = fns(fi)
        If fn.Type <> wdOMathFunctionNormalText Then
            For ai = 1 To fn.Args.Count
                Set arg = fn.Args(ai)
                argStarts(arg.Range.Start) = True
                CollectMathArgStarts arg.Functions, argStarts
            Next ai
        End If
    Next fi
    On Error GoTo 0
End Sub

Private Sub ApplyTnrEquationSpaces(ByVal eq As OMath, ByVal doc As Document)
    On Error Resume Next
    InitCaches

    Dim spRel As String, spBin As String
    spRel = ChrW(&H2005) ' Four-Per-Em Space (0.25 em)
    spBin = ChrW(&H2009) ' Thin Space (0.20 em)

    Dim argStarts As Object
    Set argStarts = CreateObject("Scripting.Dictionary")
    CollectMathArgStarts eq.Functions, argStarts

    Dim eqStart As Long, eqEnd As Long
    Dim eqText As String
    Dim useFastStr As Boolean
    eqStart = eq.Range.Start
    eqEnd = eq.Range.End
    eqText = eq.Range.Text
    useFastStr = (Len(eqText) = (eqEnd - eqStart))

    Dim p As Long, scanPos As Long, idx As Long
    Dim ch As String, prevCh As String, nextCh As String, backCh As String
    Dim spToUse As String
    Dim isUnary As Boolean
    Dim lastInsertedBefore As Long
    lastInsertedBefore = -1

    For p = eqEnd - 1 To eqStart Step -1
        If useFastStr Then
            idx = p - eqStart + 1
            ch = Mid$(eqText, idx, 1)
        Else
            ch = doc.Range(p, p + 1).Text
        End If
        If Len(ch) <> 1 Then GoTo NextChar

        If p > eqStart Then
            If useFastStr Then
                prevCh = Mid$(eqText, idx - 1, 1)
            Else
                prevCh = doc.Range(p - 1, p).Text
            End If
        Else
            prevCh = ""
        End If

        If p + 1 < eqEnd Then
            If useFastStr And lastInsertedBefore = p + 1 Then
                nextCh = spRel
            ElseIf useFastStr Then
                nextCh = Mid$(eqText, idx + 1, 1)
            Else
                nextCh = doc.Range(p + 1, p + 2).Text
            End If
        Else
            nextCh = ""
        End If

        spToUse = ""

        If InStr(1, mRelOps, ch, vbBinaryCompare) > 0 Then
            If (ch = "<" Or ch = ">") And _
               (InStr(1, "<>=", prevCh, vbBinaryCompare) > 0 Or InStr(1, "<>=", nextCh, vbBinaryCompare) > 0) Then
                spToUse = ""
            Else
                spToUse = spRel
            End If
        ElseIf InStr(1, mBinOps, ch, vbBinaryCompare) > 0 Then
            isUnary = False
            If InStr(1, mUnarySignOps, ch, vbBinaryCompare) > 0 Then
                If p = eqStart Or argStarts.exists(p) Then
                    isUnary = True
                Else
                    scanPos = p - 1
                    Do While scanPos >= eqStart
                        If useFastStr Then
                            backCh = Mid$(eqText, scanPos - eqStart + 1, 1)
                        Else
                            backCh = doc.Range(scanPos, scanPos + 1).Text
                        End If
                        If backCh = " " Or backCh = Chr$(160) Or backCh = spRel Or backCh = spBin Then
                            scanPos = scanPos - 1
                        Else
                            Exit Do
                        End If
                    Loop
                    If scanPos < eqStart Then
                        isUnary = True
                    ElseIf InStr(1, mUnaryPrevChars, backCh, vbBinaryCompare) > 0 Then
                        isUnary = True
                    End If
                End If
            End If

            If Not isUnary Then
                spToUse = spBin
            End If
        End If

        If Len(spToUse) > 0 Then
            If p + 1 < eqEnd Then
                If nextCh <> " " And nextCh <> Chr$(160) And nextCh <> spRel And nextCh <> spBin Then
                    doc.Range(p + 1, p + 1).InsertBefore spToUse
                End If
            End If
            If p > eqStart Then
                If prevCh <> " " And prevCh <> Chr$(160) And prevCh <> spRel And prevCh <> spBin Then
                    doc.Range(p, p).InsertBefore spToUse
                    lastInsertedBefore = p
                End If
            End If
        End If
NextChar:
    Next p
    On Error GoTo 0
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
    Dim ownUndo As Boolean
    Dim fastStarted As Boolean
    
    rangeText = targetRng.Text
    dollarCount = Len(rangeText) - Len(Replace(rangeText, "$", ""))
    If dollarCount < 2 And InStr(rangeText, "\[") = 0 And InStr(rangeText, "\(") = 0 Then Exit Sub
    
    ' Upgrade jika dokumen masih berformat .doc lama
    If doc.CompatibilityMode < 14 Then
        On Error Resume Next
        doc.Convert
        On Error GoTo 0
    End If
    
    On Error GoTo CleanUp
    startPosLimit = targetRng.Start
    Set endLimitRng = targetRng.Duplicate
    endLimitRng.Collapse wdCollapseEnd
    
    ownUndo = BeginUndoGroup("Konversi LaTeX ke Equation")
    BeginFastMode True, "Mengkonversi LaTeX ke Equation..."
    fastStarted = True
    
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
    Dim finalEnd As Long
    finalEnd = endLimitRng.Start
    If finalEnd > doc.Content.End Then finalEnd = doc.Content.End
    If startPosLimit <= finalEnd Then
        doc.Range(startPosLimit, finalEnd).Select
    End If

CleanUp:
    On Error Resume Next
    If fastStarted Then EndFastMode
    EndUndoGroup ownUndo
End Sub

Private Function CreateGlobalRegex(ByVal patternStr As String) As Object
    Dim rx As Object
    Set rx = CreateObject("VBScript.RegExp")
    rx.Global = True
    rx.Pattern = patternStr
    Set CreateGlobalRegex = rx
End Function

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

    If rxLatexCmd Is Nothing Then
        Set rxTextCmd = CreateGlobalRegex("\\(?:text|mathrm|textbf|operatorname)\{([^{}]*)\}")
        Set rxSqrtN = CreateGlobalRegex("\\sqrt\[([^\[\]]*)\]\{([^{}]*)\}")
        Set rxSqrt = CreateGlobalRegex("\\sqrt\{([^{}]*)\}")
        Set rxFrac = CreateGlobalRegex("\\frac\{([^{}]*)\}\{([^{}]*)\}")
        Set rxSubSup = CreateGlobalRegex("([_\^])\{([^{}]*)\}")
        Set rxBar = CreateGlobalRegex("\\bar\{([^{}]*)\}")
        Set rxHat = CreateGlobalRegex("\\hat\{([^{}]*)\}")
        Set rxVec = CreateGlobalRegex("\\vec\{([^{}]*)\}")
        Set rxBraces = CreateGlobalRegex("\{([^{}]*)\}")
        Set rxLatexCmd = CreateGlobalRegex("\\[a-zA-Z]+")
    End If

    If Len(mRelOps) = 0 Then
        mRelOps = "=<>" & ChrW(8804) & ChrW(8805) & ChrW(8800) & ChrW(8776) & ChrW(8801) & ChrW(8764) & _
                  ChrW(8594) & ChrW(8592) & ChrW(8596) & ChrW(8658) & ChrW(8660)
        mBinOps = "+-" & ChrW(8722) & ChrW(215) & ChrW(247) & ChrW(177) & ChrW(8723) & ChrW(183) & ChrW(8729)
        mUnarySignOps = "+-" & ChrW(8722) & ChrW(177) & ChrW(8723)
        mUnaryPrevChars = "([{,;:" & mRelOps & mBinOps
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
    Dim oMathRng As Range
    Dim newEq As OMath
    Dim targetType As WdOMathType
    Dim startPos As Long, innerStart As Long
    Dim rawLatex As String, cleanLinear As String
    Dim isSoloInParagraph As Boolean
    Dim paraText As String
    Dim isValidBlock As Boolean
    Dim loopGuard As Long
    Dim eqCount As Long
    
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
            Set oMathRng = eqRng.OMaths.Add(eqRng)
            
            If Err.Number = 0 And Not oMathRng Is Nothing Then
                If oMathRng.OMaths.Count > 0 Then
                    Set newEq = oMathRng.OMaths(1)
                    newEq.BuildUp
                    
                    If forceInline Or Not isSoloInParagraph Then
                        targetType = wdOMathInline
                    Else
                        targetType = wdOMathDisplay
                    End If
                    If newEq.Type <> targetType Then newEq.Type = targetType
                    
                    Set eqRng = newEq.Range
                    eqCount = eqCount + 1
                    If (eqCount And 7) = 0 Then
                        UpdateFastStatus "Mengkonversi LaTeX (" & eqCount & " persamaan)..."
                    End If
                End If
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

    ' Normalisasi pemisah desimal LaTeX {,} / {.} sebelum cek backslash (agar ekspresi tanpa \ seperti 0{,}2h tetap bersih)
    If InStr(tex, "{,}") > 0 Then tex = Replace(tex, "{,}", ",")
    If InStr(tex, "{.}") > 0 Then tex = Replace(tex, "{.}", ".")
    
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
                    tex = rxTextCmd.Replace(tex, """$1""")
                End If

                ' Akar pangkat-n & akar kuadrat: \sqrt[n]{x} -> \sqrt(n&x), \sqrt{x} -> \sqrt(x)
                If InStr(tex, "\sqrt") > 0 Then
                    tex = rxSqrtN.Replace(tex, "\sqrt($1&$2)")
                    tex = rxSqrt.Replace(tex, "\sqrt($1)")
                End If

                ' Pecahan: \frac{a}{b} -> (a)/(b)
                If InStr(tex, "\frac") > 0 Then
                    tex = rxFrac.Replace(tex, "($1)/($2)")
                End If

                ' Subscript & Superscript: x_{ab} -> x_(ab), x^{2n} -> x^(2n)
                tex = rxSubSup.Replace(tex, "$1($2)")

                ' Accents: \bar{x}, \hat{x}, \vec{x}
                If InStr(tex, "\bar") > 0 Then tex = rxBar.Replace(tex, "($1\bar)")
                If InStr(tex, "\hat") > 0 Then tex = rxHat.Replace(tex, "($1\hat)")
                If InStr(tex, "\vec") > 0 Then tex = rxVec.Replace(tex, "($1\vec)")

                If tex = prevTex Then
                    ' Fallback: ubah kurung kurawal terdalam yang tersisa agar struktur luar (mis. \frac) bisa diproses di pass berikutnya
                    If InStr(tex, "{") > 0 Then
                        tex = rxBraces.Replace(tex, "($1)")
                    End If
                    If tex = prevTex Then Exit For
                End If
            Next pass
        End If
        
        ' 6. Direct math symbol replacement (single-pass array + Join$, O(N))
        Dim matches As Object
        Set matches = rxLatexCmd.Execute(tex)
        If matches.Count > 0 Then
            Dim parts() As String
            ReDim parts(0 To matches.Count * 2)
            Dim partIdx As Long
            Dim lastPos As Long
            Dim m As Object
            Dim cmd As String
            Dim mStart As Long

            partIdx = 0
            lastPos = 1
            For Each m In matches
                mStart = m.FirstIndex + 1
                cmd = m.Value
                If mathDictCache.exists(cmd) Then
                    If mStart > lastPos Then
                        parts(partIdx) = Mid$(tex, lastPos, mStart - lastPos)
                        partIdx = partIdx + 1
                    End If
                    parts(partIdx) = mathDictCache(cmd)
                    partIdx = partIdx + 1
                    lastPos = mStart + m.Length
                End If
            Next m
            If partIdx > 0 Then
                If lastPos <= Len(tex) Then
                    parts(partIdx) = Mid$(tex, lastPos)
                    partIdx = partIdx + 1
                End If
                ReDim Preserve parts(0 To partIdx - 1)
                tex = Join$(parts, vbNullString)
            End If
        End If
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
        If Not isSilentExecution Then
            MsgBox "Kursor harus berada di dalam Equation!", vbExclamation, "Nomori Persamaan"
        End If
        Exit Sub
    End If

    CatatMacroTerakhir "NomoriPersamaanTepiKanan"

    Dim ownUndo As Boolean
    Dim fastStarted As Boolean
    ownUndo = BeginUndoGroup("Nomori Persamaan")
    BeginFastMode False, "Menomori persamaan..."
    fastStarted = True
    On Error GoTo CleanUpNumEq

    Dim eq As OMath
    Set eq = Selection.OMaths(1)
    
    ' Pastikan Display mode
    If eq.Type <> wdOMathDisplay Then eq.Type = wdOMathDisplay
    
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

CleanUpNumEq:
    Dim hadErr As Boolean
    hadErr = (Err.Number <> 0)
    On Error Resume Next
    If fastStarted Then EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0
    If Not hadErr And Not isRepeatExecution And Not isSilentExecution Then
        MsgBox "Penomoran persamaan di tepi kanan baris berhasil dipasang.", vbInformation, "Nomor Persamaan"
    End If
End Sub

' ==============================================================================
' 4. ALIGN MULTI-LINE EQUATIONS AT '=' (OMathEqArray)
' ==============================================================================
Sub SejajarkanTandaSamaDenganEquation()
    If Documents.Count = 0 Then Exit Sub

    Dim eqParas As New Collection
    Dim p As Paragraph
    For Each p In Selection.Paragraphs
        If p.Range.OMaths.Count > 0 Then
            eqParas.Add p
        End If
    Next p

    If eqParas.Count < 2 Then
        If Not isSilentExecution Then
            MsgBox "Pilih/blok minimal 2 baris equation untuk disejajarkan tanda '='-nya.", vbExclamation, "Sejajarkan '=' Equation"
        End If
        Exit Sub
    End If

    CatatMacroTerakhir "SejajarkanTandaSamaDenganEquation"

    Dim doc As Document
    Set doc = ActiveDocument

    Dim firstPara As Paragraph
    Dim lastPara As Paragraph
    Set firstPara = eqParas(1)
    Set lastPara = eqParas(eqParas.Count)

    Dim wasNormalText As Boolean
    wasNormalText = False
    On Error Resume Next
    wasNormalText = (StrComp(firstPara.Range.OMaths(1).Range.Font.Name, "Times New Roman", vbTextCompare) = 0)
    On Error GoTo 0

    Dim headingLvl As Long
    headingLvl = 0
    On Error Resume Next
    Dim curP As Paragraph
    Set curP = firstPara.Previous
    Do While Not curP Is Nothing
        If curP.OutlineLevel >= wdOutlineLevel1 And curP.OutlineLevel <= wdOutlineLevel9 Then
            headingLvl = curP.OutlineLevel
            Exit Do
        End If
        Set curP = curP.Previous
    Loop
    On Error GoTo 0

    Dim indentPt As Single
    If headingLvl >= wdOutlineLevel4 Then
        indentPt = CentimetersToPoints(1.25)
    Else
        indentPt = CentimetersToPoints(1)
    End If

    Dim ownUndo As Boolean
    Dim fastStarted As Boolean
    ownUndo = BeginUndoGroup("Sejajarkan '=' Equation")
    BeginFastMode True, "Menyejajarkan tanda '=' persamaan..."
    fastStarted = True
    On Error GoTo CleanUpAlignEq

    Dim lhsArr() As String
    Dim rhsArr() As String
    ReDim lhsArr(0 To eqParas.Count - 1)
    ReDim rhsArr(0 To eqParas.Count - 1)
    Dim idx As Long
    For idx = 1 To eqParas.Count
        Dim curPara As Paragraph
        Set curPara = eqParas(idx)
        Dim om As OMath
        Set om = curPara.Range.OMaths(1)
        RemoveTnrEquationSpaces om, doc
        On Error Resume Next
        If wasNormalText Then
            om.ConvertToMathText
            Err.Clear
        End If
        om.Linearize
        Err.Clear
        On Error GoTo CleanUpAlignEq
        Dim linTxt As String
        linTxt = Trim$(Replace(Replace(om.Range.Text, vbCr, ""), vbLf, ""))
        SplitEquationAtFirstEquals linTxt, lhsArr(idx - 1), rhsArr(idx - 1)
    Next idx

    Dim spanEnd As Long
    spanEnd = lastPara.Range.End
    If spanEnd > firstPara.Range.Start Then spanEnd = spanEnd - 1

    Dim targetRng As Range
    Set targetRng = doc.Range(firstPara.Range.Start, spanEnd)
    targetRng.Text = ""

    Dim eqTbl As Table
    Set eqTbl = doc.Tables.Add(targetRng, eqParas.Count, 2, wdWord9TableBehavior, wdAutoFitContent)
    On Error Resume Next
    eqTbl.Borders.Enable = False
    eqTbl.Rows.AllowBreakAcrossPages = False
    eqTbl.Rows.LeftIndent = indentPt
    eqTbl.TopPadding = 1
    eqTbl.BottomPadding = 2
    eqTbl.LeftPadding = 0
    eqTbl.RightPadding = 4
    With eqTbl.Range.ParagraphFormat
        .SpaceBefore = 0
        .SpaceAfter = 0
        .LineSpacingRule = wdLineSpaceSingle
        .LeftIndent = 0
        .FirstLineIndent = 0
        .Alignment = wdAlignParagraphLeft
    End With
    eqTbl.Range.Cells.VerticalAlignment = wdCellAlignVerticalCenter
    On Error GoTo CleanUpAlignEq

    For idx = 1 To eqParas.Count
        InsertEquationInCell doc, eqTbl.Cell(idx, 1), lhsArr(idx - 1), wasNormalText
        InsertEquationInCell doc, eqTbl.Cell(idx, 2), rhsArr(idx - 1), wasNormalText
    Next idx

    On Error Resume Next
    eqTbl.AllowAutoFit = True
    eqTbl.AutoFitBehavior wdAutoFitContent

    Dim selCellRng As Range
    Set selCellRng = eqTbl.Cell(1, 1).Range
    selCellRng.Collapse wdCollapseStart
    selCellRng.Select
    On Error GoTo CleanUpAlignEq

CleanUpAlignEq:
    Dim errNum As Long
    Dim errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    If fastStarted Then EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0
    If errNum <> 0 And Not isSilentExecution Then
        MsgBox "Gagal menyejajarkan tanda '=' equation: " & errDesc, vbExclamation, "Sejajarkan '=' Equation"
    End If
End Sub

Private Sub InsertEquationInCell(ByVal doc As Document, ByVal targetCell As Cell, ByVal linearText As String, ByVal applyTnr As Boolean)
    If Len(linearText) = 0 Then Exit Sub

    Dim cRng As Range
    Set cRng = targetCell.Range
    cRng.Collapse wdCollapseStart
    cRng.Text = linearText

    On Error Resume Next
    Dim oRng As Range
    Set oRng = cRng.OMaths.Add(cRng)
    If Err.Number = 0 And Not oRng Is Nothing Then
        If oRng.OMaths.Count > 0 Then
            Dim om As OMath
            Set om = oRng.OMaths(1)
            om.BuildUp
            Err.Clear
            om.Type = wdOMathInline
            Err.Clear
            If applyTnr Then ApplyEquationFont om, doc, "T"
        End If
    End If
    Err.Clear
    On Error GoTo 0
End Sub

Private Function HasOddQuotes(ByVal s As String) As Boolean
    HasOddQuotes = (((Len(s) - Len(Replace(s, """", ""))) Mod 2) = 1)
End Function

Private Sub SplitEquationAtFirstEquals(ByVal linearEq As String, ByRef outLhs As String, ByRef outRhs As String)
    Dim n As Long
    n = Len(linearEq)
    If n = 0 Then
        outLhs = ""
        outRhs = ""
        Exit Sub
    End If

    Dim i As Long
    Dim ch As String
    Dim depth As Long
    Dim inQuotes As Boolean
    Dim topEqPos As Long
    Dim anyEqPos As Long
    Dim approxPos As Long
    depth = 0
    inQuotes = False
    topEqPos = 0
    anyEqPos = 0
    approxPos = 0

    For i = 1 To n
        ch = Mid$(linearEq, i, 1)
        If ch = """" Then
            inQuotes = Not inQuotes
        ElseIf ch = "=" Then
            If anyEqPos = 0 Then anyEqPos = i
            If Not inQuotes And depth = 0 And topEqPos = 0 Then
                topEqPos = i
                Exit For
            End If
        ElseIf Not inQuotes Then
            If ch = "(" Or ch = "[" Or ch = "{" Then
                depth = depth + 1
            ElseIf ch = ")" Or ch = "]" Or ch = "}" Then
                If depth > 0 Then depth = depth - 1
            ElseIf ch = ChrW(&H2248) Or ch = ChrW(&H2264) Or ch = ChrW(&H2265) Then
                If depth = 0 And approxPos = 0 Then approxPos = i
            End If
        End If
    Next i

    Dim targetPos As Long
    targetPos = topEqPos
    If targetPos = 0 Then targetPos = anyEqPos
    If targetPos = 0 Then targetPos = approxPos

    If targetPos > 0 Then
        outLhs = Trim$(Left$(linearEq, targetPos - 1))
        outRhs = Trim$(Mid$(linearEq, targetPos))
        If HasOddQuotes(outLhs) Then outLhs = outLhs & """"
        If HasOddQuotes(outRhs) Then outRhs = """" & outRhs
    Else
        outLhs = ""
        outRhs = linearEq
    End If
End Sub
