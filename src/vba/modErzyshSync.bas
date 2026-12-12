Attribute VB_Name = "modErzyshSync"
Option Explicit

' ==============================================================================
'  ERZYSH CLOUD SYNC ENGINE (REST / SMART NOTEBOOK / ACADEMIC CONTEXT)
'  Connects Microsoft Word to Erzysh /api/gemini/sync-data using Bearer auth
'  (OAuth 2.1 PKCE token or legacy manual token fallback).
' ==============================================================================

Private m_SyncHttp As Object
Private m_CachedSyncJson As String
Private m_LastSyncAt As String

Private Function GetSyncHttp() As Object
    If m_SyncHttp Is Nothing Then
        Set m_SyncHttp = CreateObject("WinHttp.WinHttpRequest.5.1")
    End If
    m_SyncHttp.SetTimeouts 4000, 6000, 15000, 30000
    Set GetSyncHttp = m_SyncHttp
End Function

Private Function SyncEscapeJson(ByVal txt As String) As String
    Dim res As String
    res = Replace$(txt, "\", "\\")
    res = Replace$(res, """", "\""")
    res = Replace$(res, vbCrLf, "\n")
    res = Replace$(res, vbCr, "\n")
    res = Replace$(res, vbLf, "\n")
    res = Replace$(res, vbTab, "\t")
    SyncEscapeJson = res
End Function

Private Function UnescapeJsonFragment(ByVal raw As String) As String
    Dim n As Long
    n = Len(raw)
    If n = 0 Then Exit Function

    Dim parts() As String
    Dim cap As Long
    Dim cnt As Long
    cap = 64
    ReDim parts(0 To cap - 1)
    cnt = 0

    Dim i As Long
    Dim spanStart As Long
    Dim ch As String
    Dim escVal As String
    Dim hexCode As String
    i = 1
    spanStart = 1

    Do While i <= n
        ch = Mid$(raw, i, 1)
        If ch = "\" Then
            If i > spanStart Then
                If cnt >= cap Then cap = cap * 2: ReDim Preserve parts(0 To cap - 1)
                parts(cnt) = Mid$(raw, spanStart, i - spanStart)
                cnt = cnt + 1
            End If
            i = i + 1
            If i > n Then Exit Do
            ch = Mid$(raw, i, 1)
            Select Case ch
                Case "n": escVal = vbCrLf
                Case "t": escVal = vbTab
                Case "r": escVal = ""
                Case "\": escVal = "\"
                Case """": escVal = """"
                Case "/": escVal = "/"
                Case "u"
                    If i + 4 <= n Then
                        hexCode = Mid$(raw, i + 1, 4)
                        escVal = ChrW$(CLng("&H" & hexCode))
                        i = i + 4
                    Else
                        escVal = "u"
                    End If
                Case Else
                    escVal = ch
            End Select
            If Len(escVal) > 0 Then
                If cnt >= cap Then cap = cap * 2: ReDim Preserve parts(0 To cap - 1)
                parts(cnt) = escVal
                cnt = cnt + 1
            End If
            spanStart = i + 1
        End If
        i = i + 1
    Loop

    If spanStart <= n Then
        If cnt >= cap Then cap = cap * 2: ReDim Preserve parts(0 To cap - 1)
        parts(cnt) = Mid$(raw, spanStart)
        cnt = cnt + 1
    End If

    If cnt = 0 Then Exit Function
    ReDim Preserve parts(0 To cnt - 1)
    UnescapeJsonFragment = Join$(parts, "")
End Function

Private Function ExtractJsonStringField(ByVal jsonObj As String, ByVal fieldName As String) As String
    Dim keyToken As String
    keyToken = """" & fieldName & """:"
    Dim p As Long
    p = InStr(1, jsonObj, keyToken, vbBinaryCompare)
    If p = 0 Then Exit Function

    p = p + Len(keyToken)
    Dim n As Long
    n = Len(jsonObj)
    Do While p <= n And (Mid$(jsonObj, p, 1) = " " Or Mid$(jsonObj, p, 1) = vbTab)
        p = p + 1
    Loop
    If p > n Then Exit Function
    If Mid$(jsonObj, p, 1) <> """" Then Exit Function

    p = p + 1
    Dim startPos As Long
    startPos = p
    Dim escaped As Boolean
    escaped = False
    Do While p <= n
        Dim c As String
        c = Mid$(jsonObj, p, 1)
        If escaped Then
            escaped = False
        ElseIf c = "\" Then
            escaped = True
        ElseIf c = """" Then
            ExtractJsonStringField = UnescapeJsonFragment(Mid$(jsonObj, startPos, p - startPos))
            Exit Function
        End If
        p = p + 1
    Loop
End Function

Private Function ExtractJsonArraySlice(ByVal json As String, ByVal keyName As String) As String
    Dim keyToken As String
    keyToken = """" & keyName & """:"
    Dim p As Long
    p = InStr(1, json, keyToken, vbBinaryCompare)
    If p = 0 Then Exit Function

    p = InStr(p + Len(keyToken), json, "[")
    If p = 0 Then Exit Function

    Dim depth As Long
    Dim inStrFlag As Boolean
    Dim escFlag As Boolean
    Dim i As Long
    Dim ch As String
    Dim n As Long
    n = Len(json)
    depth = 0
    inStrFlag = False
    escFlag = False

    For i = p To n
        ch = Mid$(json, i, 1)
        If inStrFlag Then
            If escFlag Then
                escFlag = False
            ElseIf ch = "\" Then
                escFlag = True
            ElseIf ch = """" Then
                inStrFlag = False
            End If
        Else
            If ch = """" Then
                inStrFlag = True
            ElseIf ch = "[" Then
                depth = depth + 1
            ElseIf ch = "]" Then
                depth = depth - 1
                If depth = 0 Then
                    ExtractJsonArraySlice = Mid$(json, p, i - p + 1)
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

Private Function SplitTopLevelJsonObjects(ByVal arraySlice As String) As Collection
    Dim items As New Collection
    Dim n As Long
    n = Len(arraySlice)
    If n < 2 Then
        Set SplitTopLevelJsonObjects = items
        Exit Function
    End If

    Dim depth As Long
    Dim inStrFlag As Boolean
    Dim escFlag As Boolean
    Dim objStart As Long
    Dim i As Long
    Dim ch As String
    depth = 0
    inStrFlag = False
    escFlag = False
    objStart = 0

    For i = 1 To n
        ch = Mid$(arraySlice, i, 1)
        If inStrFlag Then
            If escFlag Then
                escFlag = False
            ElseIf ch = "\" Then
                escFlag = True
            ElseIf ch = """" Then
                inStrFlag = False
            End If
        Else
            If ch = """" Then
                inStrFlag = True
            ElseIf ch = "{" Then
                If depth = 0 Then objStart = i
                depth = depth + 1
            ElseIf ch = "}" Then
                depth = depth - 1
                If depth = 0 And objStart > 0 Then
                    items.Add Mid$(arraySlice, objStart, i - objStart + 1)
                    objStart = 0
                End If
            End If
        End If
    Next i

    Set SplitTopLevelJsonObjects = items
End Function

Private Function SendErzyshApiRequest(ByVal method As String, ByVal endpointPath As String, Optional ByVal jsonBody As String = "") As String
    On Error GoTo ErrReq

    Dim token As String
    token = GetErzyshAccessToken(True)
    If Len(token) = 0 Then Exit Function

    Dim url As String
    url = GetErzyshBaseUrl() & endpointPath

    Dim http As Object
    Set http = GetSyncHttp()
    http.Open method, url, False
    http.setRequestHeader "Authorization", "Bearer " & token
    http.setRequestHeader "Accept", "application/json"
    If Len(jsonBody) > 0 Then
        http.setRequestHeader "Content-Type", "application/json; charset=utf-8"
        http.send jsonBody
    Else
        http.send
    End If

    ' One transparent retry on HTTP 401 via refresh_token
    If http.Status = 401 Then
        If RefreshErzyshAccessToken() Then
            token = GetErzyshAccessToken(False)
            http.Open method, url, False
            http.setRequestHeader "Authorization", "Bearer " & token
            http.setRequestHeader "Accept", "application/json"
            If Len(jsonBody) > 0 Then
                http.setRequestHeader "Content-Type", "application/json; charset=utf-8"
                http.send jsonBody
            Else
                http.send
            End If
        End If
    End If

    If http.Status >= 200 And http.Status < 300 Then
        SendErzyshApiRequest = http.responseText
    Else
        If Not isSilentExecution Then
            MsgBox "Erzysh Cloud API error (HTTP " & CStr(http.Status) & "):" & vbCrLf & Left$(http.responseText, 260), _
                   vbExclamation, "Erzysh Cloud Sync"
        End If
        SendErzyshApiRequest = ""
    End If
    Exit Function

ErrReq:
    Set m_SyncHttp = Nothing
    If Not isSilentExecution Then
        MsgBox "Gagal menghubungi Erzysh Cloud:" & vbCrLf & Err.Description, vbCritical, "Erzysh Cloud Network Error"
    End If
    SendErzyshApiRequest = ""
End Function

Private Function GetContextCacheFilePath() As String
    Dim dirPath As String
    dirPath = Environ$("LOCALAPPDATA") & "\ErzyshVBA"
    On Error Resume Next
    If Len(Dir$(dirPath, vbDirectory)) = 0 Then MkDir dirPath
    On Error GoTo 0
    GetContextCacheFilePath = dirPath & "\sync-context.json"
End Function

Private Sub SaveContextCacheToDisk(ByVal jsonText As String)
    On Error Resume Next
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Dim ts As Object
    Set ts = fso.CreateTextFile(GetContextCacheFilePath(), True, True)
    ts.Write jsonText
    ts.Close
    On Error GoTo 0
End Sub

Private Function LoadContextJson() As String
    If Len(m_CachedSyncJson) > 0 Then
        LoadContextJson = m_CachedSyncJson
        Exit Function
    End If

    On Error Resume Next
    Dim p As String
    p = GetContextCacheFilePath()
    If Len(Dir$(p)) > 0 Then
        Dim fso As Object
        Set fso = CreateObject("Scripting.FileSystemObject")
        Dim ts As Object
        Set ts = fso.OpenTextFile(p, 1, False, -1)
        m_CachedSyncJson = ts.ReadAll
        ts.Close
    End If
    On Error GoTo 0
    LoadContextJson = m_CachedSyncJson
End Function

Public Function GetCachedErzyshMeta(ByVal metaKey As String, Optional ByVal fallbackVal As String = "") As String
    Dim val As String
    val = Trim$(GetSettingCached("ErzyshSync", "Meta_" & metaKey, ""))
    If Len(val) > 0 Then
        GetCachedErzyshMeta = val
    Else
        GetCachedErzyshMeta = fallbackVal
    End If
End Function

Public Function GetErzyshPromptContextSnippet() As String
    Dim rawJson As String
    rawJson = LoadContextJson()
    If Len(rawJson) = 0 Then Exit Function

    Dim notesSlice As String
    notesSlice = ExtractJsonArraySlice(rawJson, "notes")
    Dim noteObjs As Collection
    Set noteObjs = SplitTopLevelJsonObjects(notesSlice)
    If noteObjs.Count = 0 Then Exit Function

    Dim snippet As String
    Dim idx As Long
    Dim maxItems As Long
    maxItems = noteObjs.Count
    If maxItems > 3 Then maxItems = 3

    For idx = 1 To maxItems
        Dim nTitle As String
        Dim nCourse As String
        Dim nBody As String
        nTitle = ExtractJsonStringField(CStr(noteObjs(idx)), "title")
        nCourse = ExtractJsonStringField(CStr(noteObjs(idx)), "linkedCourse")
        nBody = Left$(ExtractJsonStringField(CStr(noteObjs(idx)), "content"), 320)
        snippet = snippet & "- [" & nTitle & IIf(Len(nCourse) > 0, " / " & nCourse, "") & "]: " & nBody & vbCrLf
    Next idx

    GetErzyshPromptContextSnippet = Trim$(snippet)
End Function

' ==============================================================================
' 1. PULL ACADEMIC & SMART NOTEBOOK CONTEXT
' ==============================================================================
Public Sub ErzyshSyncPullContext()
    CatatMacroTerakhir "ErzyshSyncPullContext"

    UpdateFastStatus "Erzysh Sync: Menarik data Smart Notebook, tugas & jadwal...", True
    Dim resp As String
    resp = SendErzyshApiRequest("GET", "/api/gemini/sync-data")
    UpdateFastStatus "", True

    If Len(resp) = 0 Then Exit Sub

    m_CachedSyncJson = resp
    m_LastSyncAt = Format$(Now, "dd mmm yyyy HH:nn")
    SaveContextCacheToDisk resp
    SaveSettingCached "ErzyshSync", "LastSyncAt", m_LastSyncAt

    Dim uname As String
    uname = ExtractJsonStringField(resp, "username")
    If Len(uname) > 0 Then
        SaveSettingCached "ErzyshSync", "Username", uname
        InvalidateErzyshRibbon
    End If

    Dim notesCol As Collection
    Dim tasksCol As Collection
    Dim schedCol As Collection
    Set notesCol = SplitTopLevelJsonObjects(ExtractJsonArraySlice(resp, "notes"))
    Set tasksCol = SplitTopLevelJsonObjects(ExtractJsonArraySlice(resp, "tasks"))
    Set schedCol = SplitTopLevelJsonObjects(ExtractJsonArraySlice(resp, "customSchedules"))

    ' Cache latest course / task title for smart template autofill
    If tasksCol.Count > 0 Then
        Dim topMk As String
        Dim topJudul As String
        topMk = ExtractJsonStringField(CStr(tasksCol(1)), "mataKuliah")
        topJudul = ExtractJsonStringField(CStr(tasksCol(1)), "judul")
        If Len(topMk) > 0 Then SaveSettingCached "ErzyshSync", "Meta_Course", topMk
        If Len(topJudul) > 0 Then SaveSettingCached "ErzyshSync", "Meta_Title", topJudul
    End If
    If Len(uname) > 0 Then
        SaveSettingCached "ErzyshSync", "Meta_Author", UCase$(uname)
    End If

    If Not isSilentExecution Then
        MsgBox "SINKRONISASI ERZYSH CLOUD BERHASIL!" & vbCrLf & vbCrLf & _
               "Akun          : @" & IIf(Len(uname) > 0, uname, GetErzyshUsername()) & vbCrLf & _
               "Smart Notes   : " & CStr(notesCol.Count) & " catatan" & vbCrLf & _
               "Tugas & Event : " & CStr(tasksCol.Count) & " item" & vbCrLf & _
               "Jadwal Khusus : " & CStr(schedCol.Count) & " jadwal" & vbCrLf & _
               "Waktu Sync    : " & m_LastSyncAt, _
               vbInformation, "Erzysh Cloud Sync"
    End If
End Sub

' ==============================================================================
' 2. INSERT SMART NOTEBOOK NOTE AT CURSOR
' ==============================================================================
Public Sub ErzyshInsertNoteToDoc()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "ErzyshInsertNoteToDoc"

    Dim rawJson As String
    rawJson = LoadContextJson()
    If Len(rawJson) = 0 Then
        ErzyshSyncPullContext
        rawJson = LoadContextJson()
        If Len(rawJson) = 0 Then Exit Sub
    End If

    Dim noteObjs As Collection
    Set noteObjs = SplitTopLevelJsonObjects(ExtractJsonArraySlice(rawJson, "notes"))
    If noteObjs.Count = 0 Then
        MsgBox "Belum ada catatan di Erzysh Smart Notebook Anda (atau klik Pull Konteks untuk menyegarkan).", vbInformation, "Sisip Smart Note"
        Exit Sub
    End If

    Dim maxShow As Long
    maxShow = noteObjs.Count
    If maxShow > 15 Then maxShow = 15

    Dim menuText As String
    menuText = "=== PILIH CATATAN ERZYSH SMART NOTEBOOK ===" & vbCrLf & vbCrLf
    Dim i As Long
    For i = 1 To maxShow
        Dim itemObj As String
        itemObj = CStr(noteObjs(i))
        Dim tTitle As String
        Dim tFolder As String
        tTitle = ExtractJsonStringField(itemObj, "title")
        tFolder = ExtractJsonStringField(itemObj, "folder")
        menuText = menuText & CStr(i) & ". [" & IIf(Len(tFolder) > 0, tFolder, "Umum") & "] " & tTitle & vbCrLf
    Next i
    menuText = menuText & vbCrLf & "Masukkan nomor catatan (1 - " & CStr(maxShow) & "):"

    Dim choiceStr As String
    choiceStr = Trim$(InputBox(menuText, "Sisip Catatan Smart Notebook", "1"))
    If Len(choiceStr) = 0 Then Exit Sub
    If Not IsNumeric(choiceStr) Then Exit Sub

    Dim idx As Long
    idx = CLng(choiceStr)
    If idx < 1 Or idx > maxShow Then
        MsgBox "Nomor catatan di luar jangkauan!", vbExclamation, "Sisip Smart Note"
        Exit Sub
    End If

    Dim pickedObj As String
    pickedObj = CStr(noteObjs(idx))
    Dim pickedTitle As String
    Dim pickedBody As String
    pickedTitle = ExtractJsonStringField(pickedObj, "title")
    pickedBody = ExtractJsonStringField(pickedObj, "content")

    Dim ownUndo As Boolean
    BeginFastMode True, "Menyisipkan catatan Smart Notebook..."
    ownUndo = BeginUndoGroup("Sisip Erzysh Note: " & pickedTitle)
    On Error GoTo CleanInsertNote

    Dim rng As Range
    Set rng = Selection.Range
    rng.Text = pickedTitle & vbCrLf & pickedBody & vbCrLf
    rng.Collapse wdCollapseEnd
    rng.Select

CleanInsertNote:
    On Error Resume Next
    EndUndoGroup ownUndo
    EndFastMode
    On Error GoTo 0
End Sub

' ==============================================================================
' 3. SAVE SELECTED TEXT TO ERZYSH SMART NOTEBOOK
' ==============================================================================
Public Sub ErzyshSaveSelectionToNote()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "ErzyshSaveSelectionToNote"

    Dim targetRng As Range
    If Selection.Type <> wdSelectionIP And Selection.End > Selection.Start Then
        Set targetRng = Selection.Range
    Else
        Set targetRng = Selection.Paragraphs(1).Range
    End If

    Dim bodyText As String
    bodyText = Trim$(targetRng.Text)
    If Len(bodyText) = 0 Then
        MsgBox "Silakan blok teks atau letakkan kursor pada paragraf yang ingin disimpan ke Smart Notebook!", vbExclamation, "Simpan ke Notebook"
        Exit Sub
    End If

    Dim defaultTitle As String
    defaultTitle = Left$(Replace$(bodyText, vbCr, " "), 55)
    Dim noteTitle As String
    noteTitle = Trim$(InputBox("Judul catatan baru di Erzysh Smart Notebook:", "Simpan ke Smart Notebook", defaultTitle))
    If Len(noteTitle) = 0 Then Exit Sub

    Dim folderName As String
    folderName = Trim$(InputBox("Folder tujuan (mis. Kuliah, Pribadi, Umum):", "Folder Smart Notebook", "Kuliah"))
    If Len(folderName) = 0 Then folderName = "Kuliah"

    Dim courseName As String
    courseName = GetCachedErzyshMeta("Course", "")

    Dim payload As String
    payload = "{""action"":""create_note"",""note"":{" & _
              """title"":""" & SyncEscapeJson(noteTitle) & """," & _
              """content"":""" & SyncEscapeJson(bodyText) & """," & _
              """folder"":""" & SyncEscapeJson(folderName) & """," & _
              """tags"":[""ms-word"",""erzysh-addin""]" & _
              IIf(Len(courseName) > 0, ",""linkedCourse"":""" & SyncEscapeJson(courseName) & """", "") & _
              "}}"

    UpdateFastStatus "Menyimpan teks ke Erzysh Smart Notebook...", True
    Dim resp As String
    resp = SendErzyshApiRequest("POST", "/api/gemini/sync-data", payload)
    UpdateFastStatus "", True

    If Len(resp) > 0 Then
        ' Clear cache so next insert reflects the newly saved note
        m_CachedSyncJson = ""
        MsgBox "Catatan '" & noteTitle & "' berhasil disimpan ke Erzysh Smart Notebook (Folder: " & folderName & ")!", _
               vbInformation, "Tersimpan ke Erzysh"
    End If
End Sub

' ==============================================================================
' 4. AI DRAFT FROM SMART NOTEBOOK NOTE
' ==============================================================================
Public Sub ErzyshAIDraftFromNote()
    If Documents.Count = 0 Then Exit Sub
    CatatMacroTerakhir "ErzyshAIDraftFromNote"

    Dim rawJson As String
    rawJson = LoadContextJson()
    If Len(rawJson) = 0 Then
        ErzyshSyncPullContext
        rawJson = LoadContextJson()
        If Len(rawJson) = 0 Then Exit Sub
    End If

    Dim noteObjs As Collection
    Set noteObjs = SplitTopLevelJsonObjects(ExtractJsonArraySlice(rawJson, "notes"))
    If noteObjs.Count = 0 Then
        MsgBox "Tidak ada catatan Smart Notebook tersedia untuk dijadikan sumber AI Draft.", vbExclamation, "AI Draft dari Note"
        Exit Sub
    End If

    Dim maxShow As Long
    maxShow = noteObjs.Count
    If maxShow > 12 Then maxShow = 12

    Dim menuText As String
    menuText = "=== PILIH CATATAN SUMBER UNTUK AI DRAFT ===" & vbCrLf & vbCrLf
    Dim i As Long
    For i = 1 To maxShow
        menuText = menuText & CStr(i) & ". " & ExtractJsonStringField(CStr(noteObjs(i)), "title") & vbCrLf
    Next i
    menuText = menuText & vbCrLf & "Masukkan nomor catatan (1 - " & CStr(maxShow) & "):"

    Dim pickStr As String
    pickStr = Trim$(InputBox(menuText, "AI Draft dari Note", "1"))
    If Len(pickStr) = 0 Or Not IsNumeric(pickStr) Then Exit Sub

    Dim idx As Long
    idx = CLng(pickStr)
    If idx < 1 Or idx > maxShow Then Exit Sub

    Dim noteTitle As String
    Dim noteBody As String
    noteTitle = ExtractJsonStringField(CStr(noteObjs(idx)), "title")
    noteBody = Left$(ExtractJsonStringField(CStr(noteObjs(idx)), "content"), 8000)

    Dim userInstruction As String
    userInstruction = Trim$(InputBox( _
        "Instruksi penulisan untuk Gemini AI berdasarkan catatan '" & noteTitle & "':" & vbCrLf & _
        "(Contoh: 'Susun 2 paragraf pembahasan formal untuk BAB IV')", _
        "Instruksi AI Draft", "Susun paragraf pembahasan ilmiah formal yang runtut dan objektif dalam Bahasa Indonesia"))
    If Len(userInstruction) = 0 Then Exit Sub

    Dim prompt As String
    prompt = "You are a civil engineering thesis co-author. Draft formal academic paragraphs in Indonesian based strictly on the user's Erzysh Smart Notebook note below." & vbCrLf & _
             "Instruction: " & userInstruction & vbCrLf & _
             "Rules: Return ONLY clean academic prose without markdown fences, bullet clutter, or preamble." & vbCrLf & vbCrLf & _
             "Note Title: " & noteTitle & vbCrLf & _
             "Note Content:" & vbCrLf & noteBody

    Dim aiDraft As String
    aiDraft = CallGeminiWithPrompt(prompt, "Erzysh AI Draft: Menyusun paragraf dari Smart Notebook...")
    If Len(Trim$(aiDraft)) = 0 Then Exit Sub

    If MsgBox("HASIL AI DRAFT DARI CATATAN [" & noteTitle & "]:" & vbCrLf & vbCrLf & _
              Left$(aiDraft, 1200) & vbCrLf & vbCrLf & _
              "Sisipkan draft ini pada posisi kursor saat ini?", vbQuestion + vbYesNo, "AI Draft Selesai") = vbYes Then
        Dim ownUndo As Boolean
        BeginFastMode True, "Menyisipkan AI Draft..."
        ownUndo = BeginUndoGroup("Erzysh AI Draft: " & noteTitle)
        On Error GoTo CleanDraft
        Dim rng As Range
        Set rng = Selection.Range
        rng.Text = aiDraft & vbCrLf
        rng.Collapse wdCollapseEnd
        rng.Select
CleanDraft:
        On Error Resume Next
        EndUndoGroup ownUndo
        EndFastMode
        On Error GoTo 0
    End If
End Sub

' ==============================================================================
' 5. MANUAL FALLBACK TOKEN & INTERACTIVE WEB HELP
' ==============================================================================
Public Sub ErzyshSetupManualToken()
    Dim curTok As String
    curTok = GetSettingCached("ErzyshSync", "ManualToken", "")
    Dim newTok As String
    newTok = InputBox("Masukkan Manual Sync Token dari halaman Erzysh (/apps/msword-addins#setup):" & vbCrLf & _
                      "(Gunakan fallback ini hanya jika login browser 127.0.0.1 diblokir firewall)", _
                      "Erzysh Manual Sync Token", curTok)
    If StrPtr(newTok) = 0 Then Exit Sub
    newTok = Trim$(newTok)
    If Len(newTok) = 0 Then Exit Sub

    SaveSettingCached "ErzyshSync", "ManualToken", newTok
    SaveSettingCached "ErzyshSync", "AuthMode", "manual"
    SaveSettingCached "ErzyshSync", "ConnectedAt", Format$(Now, "yyyy-MM-dd HH:nn:ss")
    InvalidateAuthMemoryCache
    InvalidateErzyshRibbon

    ErzyshSyncPullContext
End Sub

Public Sub OpenErzyshWordHelp()
    On Error GoTo ErrHelp
    Dim helpUrl As String
    helpUrl = GetErzyshBaseUrl() & "/apps/msword-addins?source=word&v=" & ERZYSH_VERSION
    CreateObject("WScript.Shell").Run """" & helpUrl & """", 1, False
    Exit Sub
ErrHelp:
    MsgBox "Buka panduan interaktif di browser:" & vbCrLf & GetErzyshBaseUrl() & "/apps/msword-addins", _
           vbInformation, "Panduan Erzysh VBA Tools"
End Sub
