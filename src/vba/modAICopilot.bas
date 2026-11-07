Attribute VB_Name = "modAICopilot"
Option Explicit

' ==============================================================================
'  ERZYSH AI COPILOT - GOOGLE GEMINI 3.5 FLASH LITE ENGINE
'  Provides academic polishing, text-to-LaTeX conversion, and abstract translation.
'  Secured: Exclusive to Owner (Rilaptra) or Pro License.
' ==============================================================================

Private Const DEFAULT_GEMINI_MODEL As String = "gemini-3.5-flash-lite"
Private Const FALLBACK_GEMINI_MODEL As String = "gemini-2.5-flash-lite"

' ==============================================================================
' 1. ACADEMIC TEXT POLISHER
' ==============================================================================
Sub AICopilotPolesAkademik()
    If Not CheckFeatureAccess("AI Copilot Poles Akademik") Then Exit Sub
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

    StatusBar = "Erzysh AI Copilot: Menghubungi Gemini 3.5 Flash Lite..."
    Application.ScreenUpdating = False

    Dim prompt As String
    prompt = "You are a senior academic thesis reviewer and civil engineering professor. " & _
             "Rewrite and polish the following text into standard formal academic publication style (in the same language as input, Indonesian or English). " & _
             "Rules: " & _
             "1. Enhance scholarly vocabulary, sentence cohesion, and objective academic tone. " & _
             "2. Fix all grammatical, punctuation, and structural flaws. " & _
             "3. Keep all engineering symbols, numbers, references, and technical terminology unchanged. " & _
             "4. Return ONLY the polished text. Do NOT include greetings, preamble, quotes, or markdown backticks." & vbCrLf & vbCrLf & _
             "Original Text:" & vbCrLf & originalText

    Dim responseText As String
    responseText = CallGeminiAPI(apiKey, prompt)

    Application.ScreenUpdating = True
    StatusBar = ""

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
        targetRng.Text = responseText
        MsgBox "Teks berhasil diperbarui dengan gaya bahasa akademik!", vbInformation, "Selesai"
    End If
End Sub

' ==============================================================================
' 2. TEXT TO LATEX CONVERTER (NATIVE WORD EQUATION)
' ==============================================================================
Sub AICopilotTeksKeLatex()
    If Not CheckFeatureAccess("AI Copilot Teks ke LaTeX") Then Exit Sub
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "AICopilotTeksKeLatex"

    Dim inputDesc As String
    If Selection.Type <> wdSelectionIP And Selection.End > Selection.Start Then
        inputDesc = Trim$(Selection.Range.Text)
    Else
        inputDesc = InputBox("Ketik deskripsi rumus matematika/teknik dalam bahasa biasa:" & vbCrLf & _
                             "(Contoh: 'tegangan normal sigma sama dengan gaya aksial P dibagi luas penampang A')", _
                             "AI Generator Rumus LaTeX")
    End If

    If Len(Trim$(inputDesc)) = 0 Then Exit Sub

    Dim apiKey As String
    apiKey = GetGeminiApiKey(True)
    If Len(apiKey) = 0 Then Exit Sub

    StatusBar = "Erzysh AI Copilot: Mengonversi deskripsi ke rumus LaTeX..."

    Dim prompt As String
    prompt = "Convert the following description into a valid LaTeX mathematical formula. " & _
             "Rules: " & _
             "1. Output ONLY the raw LaTeX formula enclosed in $$ ... $$. " & _
             "2. Use standard symbols (e.g. \sigma, \tau, \frac, \sqrt, \int). " & _
             "3. Do NOT include any explanations, greetings, or markdown codeblocks." & vbCrLf & vbCrLf & _
             "Description: " & inputDesc

    Dim latexOutput As String
    latexOutput = Trim$(CallGeminiAPI(apiKey, prompt))
    StatusBar = ""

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

    Dim targetRng As Range
    Set targetRng = Selection.Range
    targetRng.Text = latexOutput

    ' Langsung konversi ke Equation asli Word!
    ConvertLatexInTargetRange ActiveDocument, targetRng
    MsgBox "Rumus berhasil dibuat dan dikonversi ke Equation Word!", vbInformation, "AI LaTeX Selesai"
End Sub

' ==============================================================================
' 3. ACADEMIC ABSTRACT TRANSLATOR (ID <-> EN)
' ==============================================================================
Sub AICopilotTerjemahkanAbstrak()
    If Not CheckFeatureAccess("AI Copilot Terjemah Abstrak") Then Exit Sub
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

    StatusBar = "Erzysh AI Copilot: Menerjemahkan abstrak akademik..."

    Dim prompt As String
    prompt = "You are a professional academic translator specializing in engineering and science papers. " & _
             "Translate the following abstract between Indonesian and English (if input is Indonesian, translate to English; if input is English, translate to Indonesian). " & _
             "Ensure precise technical nomenclature, formal academic terminology, and natural scholarly phrasing. " & _
             "Return ONLY the translated abstract without markdown codeblocks or comments." & vbCrLf & vbCrLf & _
             "Abstract:" & vbCrLf & srcText

    Dim translated As String
    translated = Trim$(CallGeminiAPI(apiKey, prompt))
    StatusBar = ""

    If Len(translated) = 0 Then
        MsgBox "Gagal menerjemahkan abstrak.", vbCritical, "AI Error"
        Exit Sub
    End If

    Dim msg As String
    msg = "HASIL TERJEMAHAN ABSTRAK AKADEMIK:" & vbCrLf & vbCrLf & _
          translated & vbCrLf & vbCrLf & _
          "Sisipkan hasil terjemahan di bawah teks asli?"
          
    If MsgBox(msg, vbQuestion + vbYesNo, "Terjemah Abstrak") = vbYes Then
        targetRng.InsertAfter vbCrLf & vbCrLf & translated
    End If
End Sub

' ==============================================================================
' 4. API KEY & CONFIGURATION
' ==============================================================================
Public Function GetGeminiApiKey(Optional ByVal promptIfMissing As Boolean = True) As String
    ' 1. Check Registry
    Dim k As String
    k = Trim$(GetSetting("ErzyshVBA", "AICopilot", "ApiKey", ""))
    
    ' 2. Check Environment Variable
    If Len(k) = 0 Then
        k = Trim$(Environ$("GEMINI_API_KEY"))
    End If
    
    ' 3. Prompt user if missing
    If Len(k) = 0 And promptIfMissing Then
        k = InputBox("Masukkan Google AI Studio Gemini API Key Anda:" & vbCrLf & _
                     "(Dapat diperoleh gratis dari https://aistudio.google.com/)", _
                     "Setup Gemini API Key")
        k = Trim$(k)
        If Len(k) > 0 Then
            SaveSetting "ErzyshVBA", "AICopilot", "ApiKey", k
            MsgBox "API Key berhasil disimpan di Registry perangkat ini!", vbInformation, "Setup Selesai"
        End If
    End If
    
    GetGeminiApiKey = k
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
    SaveSetting "ErzyshVBA", "AICopilot", "ApiKey", newKey
    MsgBox "API Key berhasil diperbarui!", vbInformation, "Tersimpan"
End Sub

' ==============================================================================
' 5. LOW-LEVEL HTTP CALL TO GEMINI REST API
' ==============================================================================
Private Function CallGeminiAPI(ByVal apiKey As String, ByVal promptText As String) As String
    On Error GoTo CatchErr
    
    Dim http As Object
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    
    Dim modelName As String
    modelName = GetSetting("ErzyshVBA", "AICopilot", "Model", DEFAULT_GEMINI_MODEL)
    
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
        ' Try fallback model if 3.5 flash lite is unavailable or returned 404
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
    MsgBox "Koneksi ke Gemini AI gagal: " & Err.Description, vbCritical, "Network Error"
    CallGeminiAPI = ""
End Function

Private Function EscapeJsonString(ByVal str As String) As String
    Dim res As String
    res = Replace(str, "\", "\\")
    res = Replace(res, """", "\""")
    res = Replace(res, vbCrLf, "\n")
    res = Replace(res, vbCr, "\n")
    res = Replace(res, vbLf, "\n")
    res = Replace(res, vbTab, "\t")
    EscapeJsonString = res
End Function

Private Function ExtractGeminiResponseText(ByVal json As String) As String
    On Error Resume Next
    ' Look for "text": "..." in JSON candidate response
    Dim p1 As Long, p2 As Long
    p1 = InStr(json, """text"": """)
    If p1 = 0 Then
        p1 = InStr(json, """text"":""")
        If p1 > 0 Then p1 = p1 + 8 Else Exit Function
    Else
        p1 = p1 + 9
    End If
    
    Dim i As Long, ch As String, isEscaped As Boolean, outStr As String
    For i = p1 To Len(json)
        ch = Mid$(json, i, 1)
        If isEscaped Then
            Select Case ch
                Case "n": outStr = outStr & vbCrLf
                Case "t": outStr = outStr & vbTab
                Case "\": outStr = outStr & "\"
                Case """": outStr = outStr & """"
                Case Else: outStr = outStr & ch
            End Select
            isEscaped = False
        ElseIf ch = "\" Then
            isEscaped = True
        ElseIf ch = """" Then
            Exit For
        Else
            outStr = outStr & ch
        End If
    Next i
    
    ExtractGeminiResponseText = Trim$(outStr)
End Function
