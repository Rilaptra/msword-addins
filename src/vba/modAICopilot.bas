Attribute VB_Name = "modAICopilot"
Option Explicit

' ==============================================================================
'  ERZYSH AI COPILOT - GOOGLE GEMINI 3.5 FLASH LITE ENGINE
'  Provides academic polishing, text-to-LaTeX conversion, abstract translation,
'  grammar/typo proofreading, and structured abstract generation.
'  Secured: Exclusive to Owner (Rilaptra) or Pro License.
' ==============================================================================

Private Const DEFAULT_GEMINI_MODEL As String = "gemini-3.5-flash-lite"
Private Const FALLBACK_GEMINI_MODEL As String = "gemini-2.5-flash-lite"

Private m_WinHttp As Object

Private Function GetWinHttp() As Object
    If m_WinHttp Is Nothing Then
        Set m_WinHttp = CreateObject("WinHttp.WinHttpRequest.5.1")
    End If
    ' Resolve, Connect, Send, Receive timeouts (ms)
    m_WinHttp.SetTimeouts 3000, 5000, 15000, 30000
    Set GetWinHttp = m_WinHttp
End Function

' ==============================================================================
' 1. ACADEMIC TEXT POLISHER
' ==============================================================================
Sub AICopilotPolesAkademik()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "AICopilotPolesAkademik"

    Dim targetRng As Range
    If Selection.Type <> wdSelectionIP And Selection.End > Selection.Start Then
        Set targetRng = Selection.Range
    Else
        Set targetRng = Selection.Paragraphs(1).Range
    End If

    Dim originalText As String
    originalText = Trim$(targetRng.Text)
    If Len(originalText) = 0 Then
        MsgBox "Silakan blok kalimat atau letakkan kursor pada paragraf yang ingin dipoles!", vbExclamation, "AI Copilot"
        Exit Sub
    End If

    Dim apiKey As String
    apiKey = GetGeminiApiKey(True)
    If Len(apiKey) = 0 Then Exit Sub

    UpdateFastStatus "Erzysh AI Copilot: Menghubungi Gemini 3.5 Flash Lite...", True

    Dim notebookCtx As String
    If IsErzyshConnected() Then
        notebookCtx = GetErzyshPromptContextSnippet()
    End If

    Dim prompt As String
    prompt = "You are a senior academic thesis reviewer and civil engineering professor. " & _
             "Rewrite and polish the following text into standard formal academic publication style (in the same language as input, Indonesian or English). " & _
             "Rules: " & _
             "1. Enhance scholarly vocabulary, sentence cohesion, and objective academic tone. " & _
             "2. Fix all grammatical, punctuation, and structural flaws. " & _
             "3. Keep all engineering symbols, numbers, references, and technical terminology unchanged. " & _
             "4. Return ONLY the polished text. Do NOT include greetings, preamble, quotes, or markdown backticks." & vbCrLf & _
             IIf(Len(notebookCtx) > 0, vbCrLf & "Relevant User Research Context (Erzysh Smart Notebook):" & vbCrLf & notebookCtx & vbCrLf, "") & vbCrLf & _
             "Original Text:" & vbCrLf & originalText

    Dim responseText As String
    responseText = CallGeminiAPI(apiKey, prompt)

    UpdateFastStatus "", True

    If Len(Trim$(responseText)) = 0 Then
        MsgBox "Gagal mendapatkan respon dari Gemini AI. Pastikan koneksi internet dan API Key valid.", vbCritical, "AI Error"
        Exit Sub
    End If

    ' Show preview and ask user confirmation before replacing
    Dim previewMsg As String
    previewMsg = "HASIL POLES AKADEMIK (Gemini 3.5 Flash Lite):" & vbCrLf & vbCrLf & _
                 responseText & vbCrLf & vbCrLf & _
                 "Terapkan perubahan ini menggantikan teks terpilih?"
                 
    If MsgBox(previewMsg, vbQuestion + vbYesNo, "AI Copilot Poles Akademik") = vbYes Then
        Dim ownUndo As Boolean
        Dim errOccurred As Boolean
        BeginFastMode True, "Menerapkan poles akademik..."
        ownUndo = BeginUndoGroup("AI Poles Akademik")
        On Error GoTo CleanUpPoles
        targetRng.Text = responseText
CleanUpPoles:
        If Err.Number <> 0 Then errOccurred = True
        On Error Resume Next
        EndUndoGroup ownUndo
        EndFastMode
        On Error GoTo 0
        If Not errOccurred Then
            MsgBox "Teks berhasil diperbarui dengan gaya bahasa akademik!", vbInformation, "Selesai"
        End If
    End If
End Sub

' ==============================================================================
' 2. TEXT TO LATEX CONVERTER (NATIVE WORD EQUATION)
' ==============================================================================
Sub AICopilotTeksKeLatex()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "AICopilotTeksKeLatex"

    Dim targetRng As Range
    Set targetRng = Selection.Range

    Dim inputDesc As String
    If Selection.Type <> wdSelectionIP And Selection.End > Selection.Start Then
        inputDesc = Trim$(targetRng.Text)
    Else
        inputDesc = InputBox("Ketik deskripsi rumus matematika/teknik dalam bahasa biasa:" & vbCrLf & _
                             "(Contoh: 'tegangan normal sigma sama dengan gaya aksial P dibagi luas penampang A')", _
                             "AI Generator Rumus LaTeX")
    End If

    If Len(Trim$(inputDesc)) = 0 Then Exit Sub

    Dim apiKey As String
    apiKey = GetGeminiApiKey(True)
    If Len(apiKey) = 0 Then Exit Sub

    UpdateFastStatus "Erzysh AI Copilot: Mengonversi deskripsi ke rumus LaTeX...", True

    Dim prompt As String
    prompt = "Convert the following description into a valid LaTeX mathematical formula. " & _
             "Rules: " & _
             "1. Output ONLY the raw LaTeX formula enclosed in $$ ... $$. " & _
             "2. Use standard symbols (e.g. \sigma, \tau, \frac, \sqrt, \int, \sum, \le, \ge). " & _
             "3. Do NOT include any explanations, greetings, or markdown codeblocks." & vbCrLf & vbCrLf & _
             "Description: " & inputDesc

    Dim latexOutput As String
    latexOutput = Trim$(CallGeminiAPI(apiKey, prompt))
    UpdateFastStatus "", True

    If Len(latexOutput) = 0 Then
        MsgBox "Gagal menghasilkan rumus dari AI.", vbCritical, "AI Error"
        Exit Sub
    End If

    ' Clean markdown formatting if any
    latexOutput = Replace(latexOutput, "```latex", "")
    latexOutput = Replace(latexOutput, "```", "")
    latexOutput = Trim$(latexOutput)

    If InStr(latexOutput, "$") = 0 Then
        latexOutput = "$$" & latexOutput & "$$"
    End If

    Dim ownUndo As Boolean
    Dim errOccurred As Boolean
    BeginFastMode True, "Mengonversi LaTeX ke Equation..."
    ownUndo = BeginUndoGroup("AI Teks ke LaTeX")
    On Error GoTo CleanUpAILatex
    targetRng.Text = latexOutput

    ' Langsung konversi ke Equation asli Word!
    ConvertLatexInTargetRange ActiveDocument, targetRng
CleanUpAILatex:
    If Err.Number <> 0 Then errOccurred = True
    On Error Resume Next
    EndUndoGroup ownUndo
    EndFastMode
    On Error GoTo 0
    If Not errOccurred Then
        MsgBox "Rumus berhasil dibuat dan dikonversi ke Equation Word!", vbInformation, "AI LaTeX Selesai"
    End If
End Sub

' ==============================================================================
' 3. ACADEMIC ABSTRACT TRANSLATOR (ID <-> EN)
' ==============================================================================
Sub AICopilotTerjemahkanAbstrak()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "AICopilotTerjemahkanAbstrak"

    Dim targetRng As Range
    If Selection.Type <> wdSelectionIP And Selection.End > Selection.Start Then
        Set targetRng = Selection.Range
    Else
        Set targetRng = Selection.Paragraphs(1).Range
    End If

    Dim srcText As String
    srcText = Trim$(targetRng.Text)
    If Len(srcText) = 0 Then
        MsgBox "Silakan blok paragraf abstrak yang ingin diterjemahkan!", vbExclamation, "AI Terjemah Abstrak"
        Exit Sub
    End If

    Dim apiKey As String
    apiKey = GetGeminiApiKey(True)
    If Len(apiKey) = 0 Then Exit Sub

    UpdateFastStatus "Erzysh AI Copilot: Menerjemahkan abstrak akademik...", True

    Dim prompt As String
    prompt = "You are a professional academic translator specializing in engineering and science papers. " & _
             "Translate the following abstract between Indonesian and English (if input is Indonesian, translate to English; if input is English, translate to Indonesian). " & _
             "Ensure precise technical nomenclature, formal academic terminology, and natural scholarly phrasing. " & _
             "Return ONLY the translated abstract without markdown codeblocks or comments." & vbCrLf & vbCrLf & _
             "Abstract:" & vbCrLf & srcText

    Dim translated As String
    translated = Trim$(CallGeminiAPI(apiKey, prompt))
    UpdateFastStatus "", True

    If Len(translated) = 0 Then
        MsgBox "Gagal menerjemahkan abstrak.", vbCritical, "AI Error"
        Exit Sub
    End If

    Dim msg As String
    msg = "HASIL TERJEMAHAN ABSTRAK AKADEMIK:" & vbCrLf & vbCrLf & _
          translated & vbCrLf & vbCrLf & _
          "Sisipkan hasil terjemahan di bawah teks asli?"
          
    If MsgBox(msg, vbQuestion + vbYesNo, "Terjemah Abstrak") = vbYes Then
        Dim ownUndo As Boolean
        BeginFastMode True, "Menyisipkan terjemahan abstrak..."
        ownUndo = BeginUndoGroup("AI Terjemah Abstrak")
        On Error GoTo CleanUpTerjemah
        targetRng.InsertAfter vbCrLf & vbCrLf & translated
CleanUpTerjemah:
        On Error Resume Next
        EndUndoGroup ownUndo
        EndFastMode
        On Error GoTo 0
    End If
End Sub

' ==============================================================================
' 4. AI PROOFREADER & TYPO DETECTOR
' ==============================================================================
Sub AICopilotPeriksaTataBahasa()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "AICopilotPeriksaTataBahasa"

    Dim targetRng As Range
    If Selection.Type <> wdSelectionIP And Selection.End > Selection.Start Then
        Set targetRng = Selection.Range
    Else
        Set targetRng = Selection.Paragraphs(1).Range
    End If

    Dim srcText As String
    srcText = Trim$(targetRng.Text)
    If Len(srcText) = 0 Then
        MsgBox "Silakan blok paragraf yang ingin diperiksa tata bahasa dan salah ketiknya (typo)!", vbExclamation, "AI Proofreader"
        Exit Sub
    End If

    Dim apiKey As String
    apiKey = GetGeminiApiKey(True)
    If Len(apiKey) = 0 Then Exit Sub

    UpdateFastStatus "Erzysh AI Copilot: Memeriksa tata bahasa dan ejaan ilmiah...", True

    Dim prompt As String
    prompt = "You are a proofreader for high-impact academic scientific journals. " & _
             "Proofread the following text for spelling errors (typos), punctuation, grammatical mistakes, and unnatural phrasing. " & _
             "Preserve technical jargon, numbers, citations, and mathematical formulas verbatim. " & _
             "Provide: " & vbCrLf & _
             "1. Corrected version." & vbCrLf & _
             "2. Bullet list of key corrections made." & vbCrLf & _
             "Text to proofread:" & vbCrLf & srcText

    Dim proofResult As String
    proofResult = Trim$(CallGeminiAPI(apiKey, prompt))
    UpdateFastStatus "", True

    If Len(proofResult) = 0 Then
        MsgBox "Gagal melakukan pemeriksaan dokumen oleh AI.", vbCritical, "AI Error"
        Exit Sub
    End If

    MsgBox proofResult, vbInformation, "Hasil AI Proofreading"
End Sub

' ==============================================================================
' 5. AI STRUCTURED ABSTRACT GENERATOR
' ==============================================================================
Sub AICopilotGenerateAbstrak()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "AICopilotGenerateAbstrak"

    Dim insertRng As Range
    Set insertRng = Selection.Range

    Dim targetRng As Range
    If Selection.Type <> wdSelectionIP And Selection.End > Selection.Start Then
        Set targetRng = Selection.Range
    Else
        Set targetRng = ActiveDocument.Content
    End If

    Dim srcText As String
    srcText = Left$(Trim$(targetRng.Text), 15000)
    If Len(srcText) < 100 Then
        MsgBox "Teks dokumen terlalu pendek untuk digenerate abstrak! Silakan blok bagian isi skripsi / latar belakang dan hasil.", vbExclamation, "AI Abstrak"
        Exit Sub
    End If

    Dim apiKey As String
    apiKey = GetGeminiApiKey(True)
    If Len(apiKey) = 0 Then Exit Sub

    UpdateFastStatus "Erzysh AI Copilot: Menyusun abstrak terstruktur skripsi...", True

    Dim absCtx As String
    If IsErzyshConnected() Then
        absCtx = GetErzyshPromptContextSnippet()
    End If

    Dim prompt As String
    prompt = "Based on the provided thesis excerpt, write a professional, structured academic abstract in Indonesian (approximately 200-250 words) followed by 5 relevant keywords. " & _
             "Structure must cover: Background & Problem, Objective, Methodology & Testing, Key Results & Quantified Findings, and Conclusion. " & _
             "Format: " & vbCrLf & _
             "ABSTRAK" & vbCrLf & _
             "[Abstract paragraph]" & vbCrLf & _
             "Kata Kunci: [5 keywords]" & vbCrLf & _
             IIf(Len(absCtx) > 0, vbCrLf & "Additional Research Notes (Erzysh Smart Notebook):" & vbCrLf & absCtx & vbCrLf, "") & vbCrLf & _
             "Excerpt:" & vbCrLf & srcText

    Dim abstractResult As String
    abstractResult = Trim$(CallGeminiAPI(apiKey, prompt))
    UpdateFastStatus "", True

    If Len(abstractResult) = 0 Then
        MsgBox "Gagal menyusun abstrak dari AI.", vbCritical, "AI Error"
        Exit Sub
    End If

    Dim msg As String
    msg = "HASIL DRAFT ABSTRAK AKADEMIK:" & vbCrLf & vbCrLf & _
          abstractResult & vbCrLf & vbCrLf & _
          "Sisipkan draft abstrak ini pada posisi kursor saat ini?"

    If MsgBox(msg, vbQuestion + vbYesNo, "Draft Abstrak Selesai") = vbYes Then
        Dim ownUndo As Boolean
        BeginFastMode True, "Menyisipkan draft abstrak..."
        ownUndo = BeginUndoGroup("AI Draft Abstrak")
        On Error GoTo CleanUpAbstrak
        insertRng.Text = vbCrLf & abstractResult & vbCrLf
CleanUpAbstrak:
        On Error Resume Next
        EndUndoGroup ownUndo
        EndFastMode
        On Error GoTo 0
    End If
End Sub

' ==============================================================================
' 6. API KEY & CONFIGURATION WITH AUTO-DISCOVERY
' ==============================================================================
Public Function GetGeminiApiKey(Optional ByVal promptIfMissing As Boolean = True) As String
    ' 1. Check Cached Settings / Registry
    Dim k As String
    k = Trim$(GetSettingCached("AICopilot", "ApiKey", ""))
    
    ' 2. Check Environment Variable
    If Len(k) = 0 Then
        k = Trim$(Environ$("GEMINI_API_KEY"))
    End If
    
    ' 3. Auto-Discovery from Erzysh project .env.local if present on developer machine
    If Len(k) = 0 Then
        k = DiscoverApiKeyFromLocalEnv()
        If Len(k) > 0 Then
            SaveSettingCached "AICopilot", "ApiKey", k
        End If
    End If
    
    ' 4. Prompt user if missing
    If Len(k) = 0 And promptIfMissing Then
        k = InputBox("Masukkan Google AI Studio Gemini API Key Anda:" & vbCrLf & _
                     "(Dapat diperoleh gratis dari https://aistudio.google.com/)", _
                     "Setup Gemini API Key")
        k = Trim$(k)
        If Len(k) > 0 Then
            SaveSettingCached "AICopilot", "ApiKey", k
            MsgBox "API Key berhasil disimpan di Registry perangkat ini!", vbInformation, "Setup Selesai"
        End If
    End If
    
    GetGeminiApiKey = k
End Function

Private Function DiscoverApiKeyFromLocalEnv() As String
    On Error Resume Next
    Dim envPath As String
    envPath = "C:\SHEVA\Project\erzysh\.env.local"
    
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(envPath) Then Exit Function
    
    Dim fileStream As Object
    Set fileStream = fso.OpenTextFile(envPath, 1) ' ForReading
    Dim lineStr As String
    
    Do While Not fileStream.AtEndOfStream
        lineStr = Trim$(fileStream.ReadLine)
        If InStr(1, lineStr, "GEMINI_API_KEY=", vbTextCompare) = 1 Then
            Dim keyVal As String
            keyVal = Mid$(lineStr, 16)
            keyVal = Replace(keyVal, """", "")
            keyVal = Replace(keyVal, "'", "")
            DiscoverApiKeyFromLocalEnv = Trim$(keyVal)
            fileStream.Close
            Exit Function
        End If
    Loop
    fileStream.Close
End Function

Sub AICopilotAturApiKey()
    Dim currentKey As String
    currentKey = GetGeminiApiKey(False)
    
    Dim newKey As String
    newKey = InputBox("Atur atau perbarui Google AI Studio Gemini API Key:" & vbCrLf & _
                      "(Kunci tersimpan saat ini: " & IIf(Len(currentKey) > 8, Left$(currentKey, 4) & "..." & Right$(currentKey, 4), "Belum ada") & ")", _
                      "Konfigurasi API Key", currentKey)
    If StrPtr(newKey) = 0 Then Exit Sub
    newKey = Trim$(newKey)
    SaveSettingCached "AICopilot", "ApiKey", newKey
    MsgBox "API Key berhasil diperbarui!", vbInformation, "Tersimpan"
End Sub

' ==============================================================================
' 7. SHARED PUBLIC GEMINI WRAPPER & LOW-LEVEL HTTP CALL
' ==============================================================================
Public Function CallGeminiWithPrompt(ByVal promptText As String, Optional ByVal statusMsg As String = "Erzysh AI Copilot: Menghubungi Gemini...") As String
    Dim apiKey As String
    apiKey = GetGeminiApiKey(True)
    If Len(apiKey) = 0 Then Exit Function

    UpdateFastStatus statusMsg, True
    CallGeminiWithPrompt = Trim$(CallGeminiAPI(apiKey, promptText))
    UpdateFastStatus "", True
End Function

Private Function CallGeminiAPI(ByVal apiKey As String, ByVal promptText As String) As String
    On Error GoTo CatchErr
    
    Dim http As Object
    Set http = GetWinHttp()
    
    Dim modelName As String
    modelName = GetSettingCached("AICopilot", "Model", DEFAULT_GEMINI_MODEL)
    
    Dim url As String
    url = "https://generativelanguage.googleapis.com/v1beta/models/" & modelName & ":generateContent?key=" & apiKey
    
    ' Build JSON payload safely
    Dim safePrompt As String
    safePrompt = EscapeJsonString(promptText)
    
    Dim jsonPayload As String
    jsonPayload = "{""contents"":[{""parts"":[{""text"":""" & safePrompt & """}]}]}"
    
    http.Open "POST", url, False
    http.setRequestHeader "Content-Type", "application/json"
    http.send jsonPayload
    
    If http.Status = 200 Then
        CallGeminiAPI = ExtractGeminiResponseText(http.responseText)
    Else
        ' Try fallback model if default model is unavailable
        If modelName <> FALLBACK_GEMINI_MODEL Then
            url = "https://generativelanguage.googleapis.com/v1beta/models/" & FALLBACK_GEMINI_MODEL & ":generateContent?key=" & apiKey
            http.Open "POST", url, False
            http.setRequestHeader "Content-Type", "application/json"
            http.send jsonPayload
            If http.Status = 200 Then
                CallGeminiAPI = ExtractGeminiResponseText(http.responseText)
                Exit Function
            End If
        End If
        
        MsgBox "Gemini API Error: HTTP " & http.Status & vbCrLf & Left$(http.responseText, 300), vbExclamation, "HTTP Error"
        CallGeminiAPI = ""
    End If
    Exit Function

CatchErr:
    Set m_WinHttp = Nothing
    MsgBox "Koneksi ke Gemini AI gagal: " & Err.Description, vbCritical, "Network Error"
    CallGeminiAPI = ""
End Function

Private Function EscapeJsonString(ByVal str As String) As String
    Dim res As String
    res = Replace$(str, "\", "\\")
    res = Replace$(res, """", "\""")
    res = Replace$(res, vbCrLf, "\n")
    res = Replace$(res, vbCr, "\n")
    res = Replace$(res, vbLf, "\n")
    res = Replace$(res, vbTab, "\t")
    res = Replace$(res, Chr$(8), "\b")
    res = Replace$(res, Chr$(12), "\f")
    EscapeJsonString = res
End Function

Private Function ExtractGeminiResponseText(ByVal json As String) As String
    On Error Resume Next
    Dim p1 As Long
    p1 = InStr(json, """text"": """)
    If p1 = 0 Then
        p1 = InStr(json, """text"":""")
        If p1 > 0 Then p1 = p1 + 8 Else Exit Function
    Else
        p1 = p1 + 9
    End If
    
    Dim n As Long
    n = Len(json)
    Dim buf() As String
    Dim cap As Long
    Dim cnt As Long
    cap = 128
    ReDim buf(0 To cap - 1)
    cnt = 0

    Dim i As Long, spanStart As Long
    Dim ch As String, hexCode As String, escVal As String
    i = p1
    spanStart = p1

    Do While i <= n
        ch = Mid$(json, i, 1)
        If ch = "\" Then
            If i > spanStart Then
                If cnt >= cap Then cap = cap * 2: ReDim Preserve buf(0 To cap - 1)
                buf(cnt) = Mid$(json, spanStart, i - spanStart)
                cnt = cnt + 1
            End If
            i = i + 1
            If i > n Then Exit Do
            ch = Mid$(json, i, 1)
            Select Case ch
                Case "n": escVal = vbCrLf
                Case "t": escVal = vbTab
                Case "r": escVal = ""
                Case "\": escVal = "\"
                Case """": escVal = """"
                Case "/": escVal = "/"
                Case "u"
                    If i + 4 <= n Then
                        hexCode = Mid$(json, i + 1, 4)
                        escVal = ChrW$(CLng("&H" & hexCode))
                        i = i + 4
                    Else
                        escVal = "u"
                    End If
                Case Else
                    escVal = ch
            End Select
            If Len(escVal) > 0 Then
                If cnt >= cap Then cap = cap * 2: ReDim Preserve buf(0 To cap - 1)
                buf(cnt) = escVal
                cnt = cnt + 1
            End If
            spanStart = i + 1
        ElseIf ch = """" Then
            If i > spanStart Then
                If cnt >= cap Then cap = cap * 2: ReDim Preserve buf(0 To cap - 1)
                buf(cnt) = Mid$(json, spanStart, i - spanStart)
                cnt = cnt + 1
            End If
            Exit Do
        End If
        i = i + 1
    Loop

    If cnt = 0 Then Exit Function
    ReDim Preserve buf(0 To cnt - 1)
    ExtractGeminiResponseText = Trim$(Join$(buf, ""))
End Function
