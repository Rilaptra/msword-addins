Attribute VB_Name = "modFormatPainter"
Option Explicit

' ==============================================================================
'  ERZYSH UNIVERSAL CROSS-WINDOW FORMAT PAINTER
'  Copies & pastes formatting for Images (InlineShape/Shape), Tables, and
'  Text/Paragraphs across Word windows, documents, and separate Word instances
'  via Windows Registry (direct GetSetting/SaveSetting, bypassing process cache).
' ==============================================================================

Private Const FMT_SECTION As String = "FormatClipboard"

' ==============================================================================
'  REGISTRY & LOCALE-SAFE HELPERS
' ==============================================================================

Private Sub FmtSave(ByVal key As String, ByVal val As String)
    On Error Resume Next
    SaveSetting "ErzyshVBA", FMT_SECTION, key, val
    On Error GoTo 0
End Sub

Private Function FmtLoad(ByVal key As String, Optional ByVal defaultVal As String = "") As String
    On Error Resume Next
    FmtLoad = GetSetting("ErzyshVBA", FMT_SECTION, key, defaultVal)
    On Error GoTo 0
End Function

Private Function FmtNum(ByVal v As Single) As String
    FmtNum = Trim$(Str$(v))
End Function

Private Function ParseNum(ByVal s As String, ByVal fallback As Single) As Single
    Dim t As String
    t = Trim$(s)
    If Len(t) = 0 Then
        ParseNum = fallback
    Else
        ParseNum = CSng(Val(Replace$(t, ",", ".")))
    End If
End Function

Private Function FmtLng(ByVal v As Long) As String
    FmtLng = CStr(v)
End Function

Private Function ParseLng(ByVal s As String, ByVal fallback As Long) As Long
    Dim t As String
    t = Trim$(s)
    If Len(t) = 0 Then
        ParseLng = fallback
    Else
        On Error Resume Next
        ParseLng = CLng(Val(t))
        If Err.Number <> 0 Then ParseLng = fallback
        On Error GoTo 0
    End If
End Function

' ==============================================================================
'  SELECTION DETECTION HELPERS
' ==============================================================================

Private Function IsOnlyInlineShapeSelection(ByVal sel As Selection) As Boolean
    On Error Resume Next
    If sel.InlineShapes.Count = 0 Then
        IsOnlyInlineShapeSelection = False
        Exit Function
    End If
    Dim t As String
    t = sel.Text
    t = Replace$(t, Chr$(1), "")
    t = Replace$(t, "/", "")
    t = Replace$(t, vbCr, "")
    t = Replace$(t, vbLf, "")
    t = Replace$(t, vbTab, "")
    t = Replace$(t, " ", "")
    IsOnlyInlineShapeSelection = (Len(t) = 0)
    On Error GoTo 0
End Function

Private Function IsWholeTableSelected(ByVal sel As Selection) As Boolean
    On Error Resume Next
    If sel.Tables.Count = 0 Then
        IsWholeTableSelected = False
        Exit Function
    End If
    Dim tbl As Table
    Set tbl = sel.Tables(1)
    IsWholeTableSelected = (sel.Range.Start <= tbl.Range.Start And sel.Range.End >= tbl.Range.End - 1)
    On Error GoTo 0
End Function

Private Function SelectionCoversWholeParagraph(ByVal sel As Selection) As Boolean
    On Error Resume Next
    If sel.Type = wdSelectionIP Then
        SelectionCoversWholeParagraph = True
        Exit Function
    End If
    If sel.Paragraphs.Count > 1 Then
        SelectionCoversWholeParagraph = True
        Exit Function
    End If
    Dim pRng As Range
    Set pRng = sel.Paragraphs(1).Range
    SelectionCoversWholeParagraph = (sel.Range.Start <= pRng.Start And sel.Range.End >= pRng.End - 1)
    On Error GoTo 0
End Function

' ==============================================================================
'  PUBLIC ENTRY POINTS (CTRL+SHIFT+C & CTRL+SHIFT+V)
' ==============================================================================

Public Sub SalinFormatPintar()
    If Documents.Count = 0 Then Exit Sub

    Dim sel As Selection
    Set sel = Selection

    FmtSave "CopiedAt", Format$(Now, "yyyy-mm-dd hh:nn:ss")
    FmtSave "SourceDoc", ActiveDocument.Name

    ' 1. Floating Shape / Picture
    If sel.Type = wdSelectionShape Or sel.ShapeRange.Count > 0 Then
        CaptureShapeFormat sel.ShapeRange(1)
        FmtSave "Kind", "IMAGE"
        Application.StatusBar = "Erzysh: Format gambar (floating) disalin ke clipboard lintas window!"
        Exit Sub
    End If

    ' 2. Inline Image / Picture
    If sel.Type = wdSelectionInlineShape Or (sel.InlineShapes.Count > 0 And IsOnlyInlineShapeSelection(sel)) Then
        CaptureInlineShapeFormat sel.InlineShapes(1)
        FmtSave "Kind", "IMAGE"
        Application.StatusBar = "Erzysh: Format gambar (inline) disalin ke clipboard lintas window!"
        Exit Sub
    End If

    ' 3. Whole Table
    If sel.Tables.Count > 0 And IsWholeTableSelected(sel) Then
        CaptureTableFormat sel.Tables(1)
        FmtSave "Kind", "TABLE"
        Application.StatusBar = "Erzysh: Format tabel disalin ke clipboard lintas window!"
        Exit Sub
    End If

    ' 4. Text / Paragraph (Hybrid: sync native Format Painter + Registry)
    On Error Resume Next
    sel.CopyFormat
    On Error GoTo 0

    CaptureTextParagraphFormat sel
    FmtSave "Kind", "TEXT"
    Application.StatusBar = "Erzysh: Format teks & paragraf disalin ke clipboard lintas window!"
End Sub

Public Sub TempelFormatPintar()
    If Documents.Count = 0 Then Exit Sub

    Dim kind As String
    kind = UCase$(Trim$(FmtLoad("Kind", "")))

    If Len(kind) = 0 Then
        On Error Resume Next
        Selection.PasteFormat
        On Error GoTo 0
        Application.StatusBar = "Erzysh Format Clipboard masih kosong. Tekan Ctrl+Shift+C pada sumber terlebih dahulu."
        Exit Sub
    End If

    Select Case kind
        Case "IMAGE"
            PasteImageFormat
        Case "TABLE"
            PasteTableFormat
        Case "TEXT"
            PasteTextParagraphFormat
        Case Else
            On Error Resume Next
            Selection.PasteFormat
            On Error GoTo 0
    End Select
End Sub

' ==============================================================================
'  CAPTURE: INLINE SHAPE & FLOATING SHAPE
' ==============================================================================

Private Sub CaptureInlineShapeFormat(ByVal ils As InlineShape)
    On Error Resume Next
    FmtSave "ImgIsFloating", "0"
    FmtSave "ImgWidth", FmtNum(ils.Width)
    FmtSave "ImgHeight", FmtNum(ils.Height)
    FmtSave "ImgLockAspect", IIf(ils.LockAspectRatio = -1, "1", "0")

    ' Crop
    Dim hasCrop As String
    hasCrop = "0"
    Dim cTop As Single, cBot As Single, cLeft As Single, cRight As Single
    cTop = ils.PictureFormat.CropTop
    cBot = ils.PictureFormat.CropBottom
    cLeft = ils.PictureFormat.CropLeft
    cRight = ils.PictureFormat.CropRight
    If Err.Number = 0 Then hasCrop = "1" Else Err.Clear
    FmtSave "ImgHasCrop", hasCrop
    FmtSave "ImgCropTop", FmtNum(cTop)
    FmtSave "ImgCropBottom", FmtNum(cBot)
    FmtSave "ImgCropLeft", FmtNum(cLeft)
    FmtSave "ImgCropRight", FmtNum(cRight)

    ' LineFormat
    Dim lineVis As Long, lineClr As Long, lineWt As Single, lineDash As Long
    lineVis = 0: lineClr = 0: lineWt = 0.75: lineDash = 1
    lineVis = ils.Line.Visible
    lineClr = ils.Line.ForeColor.RGB
    lineWt = ils.Line.Weight
    lineDash = ils.Line.DashStyle
    FmtSave "ImgLineVisible", IIf(lineVis = -1, "1", "0")
    FmtSave "ImgLineColor", FmtLng(lineClr)
    FmtSave "ImgLineWeight", FmtNum(lineWt)
    FmtSave "ImgLineDash", FmtLng(lineDash)

    ' Word Borders (outside border)
    Dim bVis As String, bStyle As Long, bWidth As Long, bClr As Long
    bVis = "0": bStyle = wdLineStyleNone: bWidth = wdLineWidth050pt: bClr = wdColorAutomatic
    bStyle = ils.Borders(wdBorderTop).LineStyle
    If bStyle <> wdLineStyleNone And bStyle <> wdUndefined Then
        bVis = "1"
        bWidth = ils.Borders(wdBorderTop).LineWidth
        bClr = ils.Borders(wdBorderTop).Color
    End If
    FmtSave "ImgBorderVisible", bVis
    FmtSave "ImgBorderLineStyle", FmtLng(bStyle)
    FmtSave "ImgBorderLineWidth", FmtLng(bWidth)
    FmtSave "ImgBorderColor", FmtLng(bClr)

    ' Shadow
    Dim shVis As Long
    shVis = 0
    shVis = ils.Shadow.Visible
    FmtSave "ImgShadowVisible", IIf(shVis = -1, "1", "0")

    ' Paragraph alignment & spacing of the inline image
    Dim pf As ParagraphFormat
    Set pf = ils.Range.Paragraphs(1).Format
    FmtSave "ImgParaAlign", FmtLng(pf.Alignment)
    FmtSave "ImgParaSpaceBefore", FmtNum(pf.SpaceBefore)
    FmtSave "ImgParaSpaceAfter", FmtNum(pf.SpaceAfter)
    FmtSave "ImgParaLeftIndent", FmtNum(pf.LeftIndent)
    FmtSave "ImgParaFirstLineIndent", FmtNum(pf.FirstLineIndent)
    On Error GoTo 0
End Sub

Private Sub CaptureShapeFormat(ByVal shp As Shape)
    On Error Resume Next
    FmtSave "ImgIsFloating", "1"
    FmtSave "ImgWidth", FmtNum(shp.Width)
    FmtSave "ImgHeight", FmtNum(shp.Height)
    FmtSave "ImgLockAspect", IIf(shp.LockAspectRatio = -1, "1", "0")

    ' Crop
    Dim hasCrop As String
    hasCrop = "0"
    Dim cTop As Single, cBot As Single, cLeft As Single, cRight As Single
    cTop = shp.PictureFormat.CropTop
    cBot = shp.PictureFormat.CropBottom
    cLeft = shp.PictureFormat.CropLeft
    cRight = shp.PictureFormat.CropRight
    If Err.Number = 0 Then hasCrop = "1" Else Err.Clear
    FmtSave "ImgHasCrop", hasCrop
    FmtSave "ImgCropTop", FmtNum(cTop)
    FmtSave "ImgCropBottom", FmtNum(cBot)
    FmtSave "ImgCropLeft", FmtNum(cLeft)
    FmtSave "ImgCropRight", FmtNum(cRight)

    ' LineFormat
    Dim lineVis As Long, lineClr As Long, lineWt As Single, lineDash As Long
    lineVis = 0: lineClr = 0: lineWt = 0.75: lineDash = 1
    lineVis = shp.Line.Visible
    lineClr = shp.Line.ForeColor.RGB
    lineWt = shp.Line.Weight
    lineDash = shp.Line.DashStyle
    FmtSave "ImgLineVisible", IIf(lineVis = -1, "1", "0")
    FmtSave "ImgLineColor", FmtLng(lineClr)
    FmtSave "ImgLineWeight", FmtNum(lineWt)
    FmtSave "ImgLineDash", FmtLng(lineDash)
    FmtSave "ImgBorderVisible", "0"

    ' Shadow
    Dim shVis As Long
    shVis = 0
    shVis = shp.Shadow.Visible
    FmtSave "ImgShadowVisible", IIf(shVis = -1, "1", "0")

    ' Wrap & Position
    FmtSave "ImgWrapType", FmtLng(shp.WrapFormat.Type)
    FmtSave "ImgWrapDistTop", FmtNum(shp.WrapFormat.DistanceTop)
    FmtSave "ImgWrapDistBottom", FmtNum(shp.WrapFormat.DistanceBottom)
    FmtSave "ImgWrapDistLeft", FmtNum(shp.WrapFormat.DistanceLeft)
    FmtSave "ImgWrapDistRight", FmtNum(shp.WrapFormat.DistanceRight)
    FmtSave "ImgRelHPos", FmtLng(shp.RelativeHorizontalPosition)
    FmtSave "ImgRelVPos", FmtLng(shp.RelativeVerticalPosition)
    FmtSave "ImgLeft", FmtNum(shp.Left)
    FmtSave "ImgTop", FmtNum(shp.Top)
    On Error GoTo 0
End Sub

' ==============================================================================
'  APPLY: IMAGE FORMAT (INLINE & FLOATING)
' ==============================================================================

Private Sub PasteImageFormat()
    Dim sel As Selection
    Set sel = Selection

    Dim targetIsFloating As Boolean
    Dim hasTargets As Boolean
    hasTargets = False

    If sel.Type = wdSelectionShape Or sel.ShapeRange.Count > 0 Then
        targetIsFloating = True
        hasTargets = True
    ElseIf sel.InlineShapes.Count > 0 Then
        targetIsFloating = False
        hasTargets = True
    End If

    If Not hasTargets Then
        MsgBox "Pilih/klik gambar target terlebih dahulu sebelum menekan Ctrl+Shift+V!", vbExclamation, "Paste Format Gambar"
        Exit Sub
    End If

    Dim srcW As Single, srcH As Single
    srcW = ParseNum(FmtLoad("ImgWidth", "200"), 200)
    srcH = ParseNum(FmtLoad("ImgHeight", "150"), 150)

    Dim lastMode As String
    lastMode = FmtLoad("LastImgSizeMode", "1")
    If lastMode <> "1" And lastMode <> "2" And lastMode <> "3" And lastMode <> "4" Then lastMode = "1"

    Dim modeChoice As String
    If isRepeatExecution Or isSilentExecution Then
        modeChoice = lastMode
    Else
        Dim wCm As String, hCm As String
        wCm = Format$(srcW / 28.3465, "0.00")
        hCm = Format$(srcH / 28.3465, "0.00")
        modeChoice = InputBox( _
            "=== PASTE FORMAT GAMBAR LINTAS WINDOW ===" & vbCrLf & _
            "Ukuran Sumber: " & wCm & " cm x " & hCm & " cm" & vbCrLf & vbCrLf & _
            "Pilih mode ukuran gambar:" & vbCrLf & _
            "1 = Samakan Lebar saja (jaga rasio aspek — tidak gepeng)" & vbCrLf & _
            "2 = Samakan Tinggi saja (jaga rasio aspek — tidak gepeng)" & vbCrLf & _
            "3 = Samakan Lebar & Tinggi persis" & vbCrLf & _
            "4 = Hanya Border, Crop & Alignment/Posisi (tanpa ubah ukuran)" & vbCrLf & vbCrLf & _
            "Masukkan pilihan (1 - 4):", "Paste Format Gambar", lastMode)
        If StrPtr(modeChoice) = 0 Then Exit Sub
        modeChoice = Trim$(modeChoice)
        If Len(modeChoice) = 0 Then Exit Sub
        If modeChoice <> "1" And modeChoice <> "2" And modeChoice <> "3" And modeChoice <> "4" Then
            MsgBox "Pilihan tidak valid! Masukkan angka 1 sampai 4.", vbExclamation, "Paste Format Gambar"
            Exit Sub
        End If
        FmtSave "LastImgSizeMode", modeChoice
    End If

    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Paste Format Gambar")
    BeginFastMode True, "Menerapkan format gambar..."
    On Error GoTo CleanUpImg

    Dim i As Long
    If targetIsFloating Then
        For i = 1 To sel.ShapeRange.Count
            ApplyFormatToShape sel.ShapeRange(i), modeChoice, srcW, srcH
        Next i
    Else
        For i = 1 To sel.InlineShapes.Count
            ApplyFormatToInlineShape sel.InlineShapes(i), modeChoice, srcW, srcH
        Next i
    End If

    CatatMacroTerakhir "TempelFormatPintar"

CleanUpImg:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0
    If errNum = 0 Then
        Application.StatusBar = "Erzysh: Format gambar berhasil diterapkan (Mode " & modeChoice & ")!"
    ElseIf Not isSilentExecution Then
        MsgBox "Gagal menerapkan format gambar: " & errDesc, vbExclamation, "Paste Format Gambar"
    End If
End Sub

Private Sub ApplyFormatToInlineShape(ByVal ils As InlineShape, ByVal modeChoice As String, ByVal srcW As Single, ByVal srcH As Single)
    On Error Resume Next
    Dim origW As Single, origH As Single, ratio As Single
    origW = ils.Width
    origH = ils.Height
    If origW <= 0 Then origW = 1
    If origH <= 0 Then origH = 1

    Select Case modeChoice
        Case "1" ' Samakan Lebar + jaga rasio
            ils.LockAspectRatio = -1
            ratio = origH / origW
            ils.Width = srcW
            If Abs(ils.Height - (srcW * ratio)) > 1 Then
                ils.Height = srcW * ratio
            End If
        Case "2" ' Samakan Tinggi + jaga rasio
            ils.LockAspectRatio = -1
            ratio = origW / origH
            ils.Height = srcH
            If Abs(ils.Width - (srcH * ratio)) > 1 Then
                ils.Width = srcH * ratio
            End If
        Case "3" ' Lebar & Tinggi persis
            ils.LockAspectRatio = 0
            ils.Width = srcW
            ils.Height = srcH
            ils.LockAspectRatio = IIf(FmtLoad("ImgLockAspect", "1") = "1", -1, 0)
        Case "4" ' Tanpa ubah ukuran
    End Select

    ' Crop
    If FmtLoad("ImgHasCrop", "0") = "1" Then
        ils.PictureFormat.CropTop = ParseNum(FmtLoad("ImgCropTop", "0"), 0)
        ils.PictureFormat.CropBottom = ParseNum(FmtLoad("ImgCropBottom", "0"), 0)
        ils.PictureFormat.CropLeft = ParseNum(FmtLoad("ImgCropLeft", "0"), 0)
        ils.PictureFormat.CropRight = ParseNum(FmtLoad("ImgCropRight", "0"), 0)
    End If

    ' LineFormat
    If FmtLoad("ImgLineVisible", "0") = "1" Then
        ils.Line.Visible = -1
        ils.Line.ForeColor.RGB = ParseLng(FmtLoad("ImgLineColor", "0"), 0)
        ils.Line.Weight = ParseNum(FmtLoad("ImgLineWeight", "0.75"), 0.75)
        ils.Line.DashStyle = ParseLng(FmtLoad("ImgLineDash", "1"), 1)
    Else
        ils.Line.Visible = 0
    End If

    ' Word Borders
    If FmtLoad("ImgBorderVisible", "0") = "1" Then
        Dim bStyle As Long, bWidth As Long, bClr As Long
        bStyle = ParseLng(FmtLoad("ImgBorderLineStyle", CStr(wdLineStyleSingle)), wdLineStyleSingle)
        bWidth = ParseLng(FmtLoad("ImgBorderLineWidth", CStr(wdLineWidth050pt)), wdLineWidth050pt)
        bClr = ParseLng(FmtLoad("ImgBorderColor", CStr(wdColorAutomatic)), wdColorAutomatic)
        Dim bSide As Variant
        For Each bSide In Array(wdBorderTop, wdBorderBottom, wdBorderLeft, wdBorderRight)
            ils.Borders(bSide).LineStyle = bStyle
            ils.Borders(bSide).LineWidth = bWidth
            ils.Borders(bSide).Color = bClr
        Next bSide
    Else
        ils.Borders.Enable = False
    End If

    ' Shadow
    ils.Shadow.Visible = IIf(FmtLoad("ImgShadowVisible", "0") = "1", -1, 0)

    ' Paragraph alignment & spacing (when source was inline)
    If FmtLoad("ImgIsFloating", "0") = "0" Then
        Dim pf As ParagraphFormat
        Set pf = ils.Range.Paragraphs(1).Format
        pf.Alignment = ParseLng(FmtLoad("ImgParaAlign", CStr(wdAlignParagraphCenter)), wdAlignParagraphCenter)
        pf.SpaceBefore = ParseNum(FmtLoad("ImgParaSpaceBefore", "0"), 0)
        pf.SpaceAfter = ParseNum(FmtLoad("ImgParaSpaceAfter", "0"), 0)
        pf.LeftIndent = ParseNum(FmtLoad("ImgParaLeftIndent", "0"), 0)
        pf.FirstLineIndent = ParseNum(FmtLoad("ImgParaFirstLineIndent", "0"), 0)
    End If
    On Error GoTo 0
End Sub

Private Sub ApplyFormatToShape(ByVal shp As Shape, ByVal modeChoice As String, ByVal srcW As Single, ByVal srcH As Single)
    On Error Resume Next
    Dim origW As Single, origH As Single, ratio As Single
    origW = shp.Width
    origH = shp.Height
    If origW <= 0 Then origW = 1
    If origH <= 0 Then origH = 1

    Select Case modeChoice
        Case "1"
            shp.LockAspectRatio = -1
            ratio = origH / origW
            shp.Width = srcW
            If Abs(shp.Height - (srcW * ratio)) > 1 Then
                shp.Height = srcW * ratio
            End If
        Case "2"
            shp.LockAspectRatio = -1
            ratio = origW / origH
            shp.Height = srcH
            If Abs(shp.Width - (srcH * ratio)) > 1 Then
                shp.Width = srcH * ratio
            End If
        Case "3"
            shp.LockAspectRatio = 0
            shp.Width = srcW
            shp.Height = srcH
            shp.LockAspectRatio = IIf(FmtLoad("ImgLockAspect", "1") = "1", -1, 0)
        Case "4"
    End Select

    If FmtLoad("ImgHasCrop", "0") = "1" Then
        shp.PictureFormat.CropTop = ParseNum(FmtLoad("ImgCropTop", "0"), 0)
        shp.PictureFormat.CropBottom = ParseNum(FmtLoad("ImgCropBottom", "0"), 0)
        shp.PictureFormat.CropLeft = ParseNum(FmtLoad("ImgCropLeft", "0"), 0)
        shp.PictureFormat.CropRight = ParseNum(FmtLoad("ImgCropRight", "0"), 0)
    End If

    If FmtLoad("ImgLineVisible", "0") = "1" Then
        shp.Line.Visible = -1
        shp.Line.ForeColor.RGB = ParseLng(FmtLoad("ImgLineColor", "0"), 0)
        shp.Line.Weight = ParseNum(FmtLoad("ImgLineWeight", "0.75"), 0.75)
        shp.Line.DashStyle = ParseLng(FmtLoad("ImgLineDash", "1"), 1)
    Else
        shp.Line.Visible = 0
    End If

    shp.Shadow.Visible = IIf(FmtLoad("ImgShadowVisible", "0") = "1", -1, 0)

    If FmtLoad("ImgIsFloating", "0") = "1" Then
        shp.WrapFormat.Type = ParseLng(FmtLoad("ImgWrapType", CStr(wdWrapSquare)), wdWrapSquare)
        shp.WrapFormat.DistanceTop = ParseNum(FmtLoad("ImgWrapDistTop", "0"), 0)
        shp.WrapFormat.DistanceBottom = ParseNum(FmtLoad("ImgWrapDistBottom", "0"), 0)
        shp.WrapFormat.DistanceLeft = ParseNum(FmtLoad("ImgWrapDistLeft", "9"), 9)
        shp.WrapFormat.DistanceRight = ParseNum(FmtLoad("ImgWrapDistRight", "9"), 9)
        shp.RelativeHorizontalPosition = ParseLng(FmtLoad("ImgRelHPos", CStr(wdRelativeHorizontalPositionColumn)), wdRelativeHorizontalPositionColumn)
        shp.RelativeVerticalPosition = ParseLng(FmtLoad("ImgRelVPos", CStr(wdRelativeVerticalPositionParagraph)), wdRelativeVerticalPositionParagraph)
        shp.Left = ParseNum(FmtLoad("ImgLeft", FmtNum(shp.Left)), shp.Left)
        shp.Top = ParseNum(FmtLoad("ImgTop", FmtNum(shp.Top)), shp.Top)
    End If
    On Error GoTo 0
End Sub

' ==============================================================================
'  CAPTURE & APPLY: TEXT & PARAGRAPH
' ==============================================================================

Private Sub CaptureTextParagraphFormat(ByVal sel As Selection)
    On Error Resume Next
    Dim f As Font
    Dim pf As ParagraphFormat
    Dim p As Paragraph

    Set f = sel.Font
    Set p = sel.Paragraphs(1)
    Set pf = p.Format

    FmtSave "CopyHasPara", IIf(SelectionCoversWholeParagraph(sel), "1", "0")

    ' Font
    FmtSave "FontName", f.Name
    FmtSave "FontSize", FmtNum(IIf(f.Size = wdUndefined Or f.Size <= 0, 12, f.Size))
    FmtSave "FontBold", FmtLng(IIf(f.Bold = wdUndefined, 0, f.Bold))
    FmtSave "FontItalic", FmtLng(IIf(f.Italic = wdUndefined, 0, f.Italic))
    FmtSave "FontUnderline", FmtLng(IIf(f.Underline = wdUndefined, wdUnderlineNone, f.Underline))
    FmtSave "FontStrike", FmtLng(IIf(f.StrikeThrough = wdUndefined, 0, f.StrikeThrough))
    FmtSave "FontSub", FmtLng(IIf(f.Subscript = wdUndefined, 0, f.Subscript))
    FmtSave "FontSuper", FmtLng(IIf(f.Superscript = wdUndefined, 0, f.Superscript))
    FmtSave "FontAllCaps", FmtLng(IIf(f.AllCaps = wdUndefined, 0, f.AllCaps))
    FmtSave "FontSmallCaps", FmtLng(IIf(f.SmallCaps = wdUndefined, 0, f.SmallCaps))
    FmtSave "FontColor", FmtLng(IIf(f.Color = wdUndefined, wdColorAutomatic, f.Color))
    FmtSave "FontHighlight", FmtLng(IIf(sel.Range.HighlightColorIndex = wdUndefined, wdNoHighlight, sel.Range.HighlightColorIndex))
    FmtSave "FontSpacing", FmtNum(IIf(f.Spacing = wdUndefined, 0, f.Spacing))

    ' Paragraph
    FmtSave "ParaAlign", FmtLng(IIf(pf.Alignment = wdUndefined, wdAlignParagraphLeft, pf.Alignment))
    FmtSave "ParaLeftIndent", FmtNum(IIf(pf.LeftIndent = wdUndefined, 0, pf.LeftIndent))
    FmtSave "ParaRightIndent", FmtNum(IIf(pf.RightIndent = wdUndefined, 0, pf.RightIndent))
    FmtSave "ParaFirstLineIndent", FmtNum(IIf(pf.FirstLineIndent = wdUndefined, 0, pf.FirstLineIndent))
    FmtSave "ParaSpaceBefore", FmtNum(IIf(pf.SpaceBefore = wdUndefined, 0, pf.SpaceBefore))
    FmtSave "ParaSpaceAfter", FmtNum(IIf(pf.SpaceAfter = wdUndefined, 0, pf.SpaceAfter))
    FmtSave "ParaLineSpacingRule", FmtLng(IIf(pf.LineSpacingRule = wdUndefined, wdLineSpace1pt5, pf.LineSpacingRule))
    FmtSave "ParaLineSpacing", FmtNum(IIf(pf.LineSpacing = wdUndefined, 18, pf.LineSpacing))
    FmtSave "ParaKeepWithNext", FmtLng(IIf(pf.KeepWithNext = wdUndefined, 0, pf.KeepWithNext))
    FmtSave "ParaKeepTogether", FmtLng(IIf(pf.KeepTogether = wdUndefined, 0, pf.KeepTogether))
    FmtSave "ParaShadingBg", FmtLng(IIf(p.Shading.BackgroundPatternColor = wdUndefined, wdColorAutomatic, p.Shading.BackgroundPatternColor))
    On Error GoTo 0
End Sub

Private Sub PasteTextParagraphFormat()
    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Paste Format Teks")
    BeginFastMode True, "Menerapkan format teks..."
    On Error GoTo CleanUpText

    Dim sel As Selection
    Set sel = Selection

    If sel.Type = wdSelectionIP Then
        Dim wRng As Range
        Set wRng = sel.Words(1)
        If Len(Trim$(wRng.Text)) > 0 Then
            ApplyFontProperties wRng.Font, wRng
        Else
            ApplyFontProperties sel.Font, sel.Range
        End If
        ApplyParagraphProperties sel.Paragraphs(1)
    Else
        ApplyFontProperties sel.Range.Font, sel.Range
        If FmtLoad("CopyHasPara", "1") = "1" Or SelectionCoversWholeParagraph(sel) Or sel.Paragraphs.Count > 1 Then
            Dim p As Paragraph
            For Each p In sel.Paragraphs
                ApplyParagraphProperties p
            Next p
        End If
    End If

    CatatMacroTerakhir "TempelFormatPintar"

CleanUpText:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0
    If errNum = 0 Then
        Application.StatusBar = "Erzysh: Format teks & paragraf berhasil diterapkan!"
    ElseIf Not isSilentExecution Then
        MsgBox "Gagal menerapkan format teks: " & errDesc, vbExclamation, "Paste Format Teks"
    End If
End Sub

Private Sub ApplyFontProperties(ByVal f As Font, ByVal rng As Range)
    On Error Resume Next
    Dim fName As String
    fName = FmtLoad("FontName", "")
    If Len(fName) > 0 Then f.Name = fName
    f.Size = ParseNum(FmtLoad("FontSize", "12"), 12)
    f.Bold = ParseLng(FmtLoad("FontBold", "0"), 0)
    f.Italic = ParseLng(FmtLoad("FontItalic", "0"), 0)
    f.Underline = ParseLng(FmtLoad("FontUnderline", CStr(wdUnderlineNone)), wdUnderlineNone)
    f.StrikeThrough = ParseLng(FmtLoad("FontStrike", "0"), 0)
    f.Subscript = ParseLng(FmtLoad("FontSub", "0"), 0)
    f.Superscript = ParseLng(FmtLoad("FontSuper", "0"), 0)
    f.AllCaps = ParseLng(FmtLoad("FontAllCaps", "0"), 0)
    f.SmallCaps = ParseLng(FmtLoad("FontSmallCaps", "0"), 0)
    f.Color = ParseLng(FmtLoad("FontColor", CStr(wdColorAutomatic)), wdColorAutomatic)
    f.Spacing = ParseNum(FmtLoad("FontSpacing", "0"), 0)
    rng.HighlightColorIndex = ParseLng(FmtLoad("FontHighlight", CStr(wdNoHighlight)), wdNoHighlight)
    On Error GoTo 0
End Sub

Private Sub ApplyParagraphProperties(ByVal p As Paragraph)
    On Error Resume Next
    Dim pf As ParagraphFormat
    Set pf = p.Format
    pf.Alignment = ParseLng(FmtLoad("ParaAlign", CStr(wdAlignParagraphLeft)), wdAlignParagraphLeft)
    pf.LeftIndent = ParseNum(FmtLoad("ParaLeftIndent", "0"), 0)
    pf.RightIndent = ParseNum(FmtLoad("ParaRightIndent", "0"), 0)
    pf.FirstLineIndent = ParseNum(FmtLoad("ParaFirstLineIndent", "0"), 0)
    pf.SpaceBefore = ParseNum(FmtLoad("ParaSpaceBefore", "0"), 0)
    pf.SpaceAfter = ParseNum(FmtLoad("ParaSpaceAfter", "0"), 0)
    pf.LineSpacingRule = ParseLng(FmtLoad("ParaLineSpacingRule", CStr(wdLineSpace1pt5)), wdLineSpace1pt5)
    pf.LineSpacing = ParseNum(FmtLoad("ParaLineSpacing", "18"), 18)
    pf.KeepWithNext = ParseLng(FmtLoad("ParaKeepWithNext", "0"), 0)
    pf.KeepTogether = ParseLng(FmtLoad("ParaKeepTogether", "0"), 0)
    p.Shading.BackgroundPatternColor = ParseLng(FmtLoad("ParaShadingBg", CStr(wdColorAutomatic)), wdColorAutomatic)
    On Error GoTo 0
End Sub

' ==============================================================================
'  CAPTURE & APPLY: TABLE
' ==============================================================================

Private Sub CaptureTableFormat(ByVal tbl As Table)
    On Error Resume Next
    Dim hdrCell As Cell, bodyCell As Cell
    Set hdrCell = tbl.Rows(1).Cells(1)
    If tbl.Rows.Count > 1 Then
        Set bodyCell = tbl.Rows(2).Cells(1)
    Else
        Set bodyCell = hdrCell
    End If

    ' Header
    Dim hBg As Long
    hBg = hdrCell.Shading.BackgroundPatternColor
    If hBg = wdUndefined Then hBg = tbl.Rows(1).Shading.BackgroundPatternColor
    FmtSave "TblHdrBg", FmtLng(hBg)
    FmtSave "TblHdrFg", FmtLng(hdrCell.Range.Font.Color)
    FmtSave "TblHdrFontName", hdrCell.Range.Font.Name
    FmtSave "TblHdrFontSize", FmtNum(IIf(hdrCell.Range.Font.Size = wdUndefined, 11, hdrCell.Range.Font.Size))
    FmtSave "TblHdrBold", FmtLng(IIf(hdrCell.Range.Font.Bold = wdUndefined, -1, hdrCell.Range.Font.Bold))
    FmtSave "TblHdrItalic", FmtLng(IIf(hdrCell.Range.Font.Italic = wdUndefined, 0, hdrCell.Range.Font.Italic))
    FmtSave "TblHdrAlign", FmtLng(hdrCell.Range.ParagraphFormat.Alignment)
    FmtSave "TblHdrVAlign", FmtLng(hdrCell.VerticalAlignment)

    ' Body
    FmtSave "TblBodyFontName", bodyCell.Range.Font.Name
    FmtSave "TblBodyFontSize", FmtNum(IIf(bodyCell.Range.Font.Size = wdUndefined, 11, bodyCell.Range.Font.Size))
    FmtSave "TblBodyBold", FmtLng(IIf(bodyCell.Range.Font.Bold = wdUndefined, 0, bodyCell.Range.Font.Bold))
    FmtSave "TblBodyItalic", FmtLng(IIf(bodyCell.Range.Font.Italic = wdUndefined, 0, bodyCell.Range.Font.Italic))
    FmtSave "TblBodyColor", FmtLng(bodyCell.Range.Font.Color)
    FmtSave "TblBodyAlign", FmtLng(bodyCell.Range.ParagraphFormat.Alignment)
    FmtSave "TblBodyLineRule", FmtLng(bodyCell.Range.ParagraphFormat.LineSpacingRule)
    FmtSave "TblBodyLineSpacing", FmtNum(bodyCell.Range.ParagraphFormat.LineSpacing)
    FmtSave "TblBodySpaceBefore", FmtNum(bodyCell.Range.ParagraphFormat.SpaceBefore)
    FmtSave "TblBodySpaceAfter", FmtNum(bodyCell.Range.ParagraphFormat.SpaceAfter)

    ' Table Layout & Padding
    FmtSave "TblTopPad", FmtNum(tbl.TopPadding)
    FmtSave "TblBottomPad", FmtNum(tbl.BottomPadding)
    FmtSave "TblLeftPad", FmtNum(tbl.LeftPadding)
    FmtSave "TblRightPad", FmtNum(tbl.RightPadding)
    FmtSave "TblAlign", FmtLng(tbl.Rows.Alignment)
    FmtSave "TblPrefWidthType", FmtLng(tbl.PreferredWidthType)
    FmtSave "TblPrefWidth", FmtNum(tbl.PreferredWidth)

    ' Borders
    SaveBorderSide tbl, wdBorderTop, "Top"
    SaveBorderSide tbl, wdBorderBottom, "Bottom"
    SaveBorderSide tbl, wdBorderLeft, "Left"
    SaveBorderSide tbl, wdBorderRight, "Right"
    SaveBorderSide tbl, wdBorderHorizontal, "InsideH"
    SaveBorderSide tbl, wdBorderVertical, "InsideV"
    On Error GoTo 0
End Sub

Private Sub SaveBorderSide(ByVal tbl As Table, ByVal bType As Long, ByVal prefix As String)
    On Error Resume Next
    FmtSave "TblBorder" & prefix & "Style", FmtLng(tbl.Borders(bType).LineStyle)
    FmtSave "TblBorder" & prefix & "Width", FmtLng(tbl.Borders(bType).LineWidth)
    FmtSave "TblBorder" & prefix & "Color", FmtLng(tbl.Borders(bType).Color)
    On Error GoTo 0
End Sub

Private Sub PasteTableFormat()
    If Selection.Tables.Count = 0 Then
        MsgBox "Letakkan kursor di dalam tabel atau pilih tabel target terlebih dahulu!", vbExclamation, "Paste Format Tabel"
        Exit Sub
    End If

    Dim ownUndo As Boolean
    ownUndo = BeginUndoGroup("Paste Format Tabel")
    BeginFastMode True, "Menerapkan format tabel..."
    On Error GoTo CleanUpTbl

    Dim tbl As Table
    For Each tbl In Selection.Tables
        ApplyTableFormat tbl
    Next tbl

    CatatMacroTerakhir "TempelFormatPintar"

CleanUpTbl:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    On Error GoTo 0
    If errNum = 0 Then
        Application.StatusBar = "Erzysh: Format tabel berhasil diterapkan!"
    ElseIf Not isSilentExecution Then
        MsgBox "Gagal menerapkan format tabel: " & errDesc, vbExclamation, "Paste Format Tabel"
    End If
End Sub

Private Sub ApplyTableFormat(ByVal tbl As Table)
    On Error Resume Next
    tbl.TopPadding = ParseNum(FmtLoad("TblTopPad", "0"), 0)
    tbl.BottomPadding = ParseNum(FmtLoad("TblBottomPad", "0"), 0)
    tbl.LeftPadding = ParseNum(FmtLoad("TblLeftPad", "5.4"), 5.4)
    tbl.RightPadding = ParseNum(FmtLoad("TblRightPad", "5.4"), 5.4)
    tbl.Rows.Alignment = ParseLng(FmtLoad("TblAlign", CStr(wdAlignRowLeft)), wdAlignRowLeft)

    Dim pwType As Long
    pwType = ParseLng(FmtLoad("TblPrefWidthType", CStr(wdPreferredWidthAuto)), wdPreferredWidthAuto)
    If pwType <> wdPreferredWidthAuto Then
        tbl.PreferredWidthType = pwType
        tbl.PreferredWidth = ParseNum(FmtLoad("TblPrefWidth", "0"), 0)
    End If

    ' Body formatting across entire table first
    Dim bFont As String
    bFont = FmtLoad("TblBodyFontName", "")
    If Len(bFont) > 0 Then tbl.Range.Font.Name = bFont
    tbl.Range.Font.Size = ParseNum(FmtLoad("TblBodyFontSize", "11"), 11)
    tbl.Range.Font.Bold = ParseLng(FmtLoad("TblBodyBold", "0"), 0)
    tbl.Range.Font.Italic = ParseLng(FmtLoad("TblBodyItalic", "0"), 0)
    tbl.Range.Font.Color = ParseLng(FmtLoad("TblBodyColor", CStr(wdColorAutomatic)), wdColorAutomatic)
    tbl.Range.ParagraphFormat.Alignment = ParseLng(FmtLoad("TblBodyAlign", CStr(wdAlignParagraphLeft)), wdAlignParagraphLeft)
    tbl.Range.ParagraphFormat.LineSpacingRule = ParseLng(FmtLoad("TblBodyLineRule", CStr(wdLineSpace1pt5)), wdLineSpace1pt5)
    tbl.Range.ParagraphFormat.LineSpacing = ParseNum(FmtLoad("TblBodyLineSpacing", "18"), 18)
    tbl.Range.ParagraphFormat.SpaceBefore = ParseNum(FmtLoad("TblBodySpaceBefore", "0"), 0)
    tbl.Range.ParagraphFormat.SpaceAfter = ParseNum(FmtLoad("TblBodySpaceAfter", "0"), 0)

    ' Header row formatting (Row 1)
    If tbl.Rows.Count >= 1 Then
        Dim hRng As Range
        Set hRng = tbl.Rows(1).Range
        tbl.Rows(1).Shading.BackgroundPatternColor = ParseLng(FmtLoad("TblHdrBg", CStr(wdColorAutomatic)), wdColorAutomatic)
        Dim hFont As String
        hFont = FmtLoad("TblHdrFontName", "")
        If Len(hFont) > 0 Then hRng.Font.Name = hFont
        hRng.Font.Size = ParseNum(FmtLoad("TblHdrFontSize", "11"), 11)
        hRng.Font.Bold = ParseLng(FmtLoad("TblHdrBold", "-1"), -1)
        hRng.Font.Italic = ParseLng(FmtLoad("TblHdrItalic", "0"), 0)
        hRng.Font.Color = ParseLng(FmtLoad("TblHdrFg", CStr(wdColorAutomatic)), wdColorAutomatic)
        hRng.ParagraphFormat.Alignment = ParseLng(FmtLoad("TblHdrAlign", CStr(wdAlignParagraphCenter)), wdAlignParagraphCenter)
        tbl.Rows(1).Cells.VerticalAlignment = ParseLng(FmtLoad("TblHdrVAlign", CStr(wdCellAlignVerticalCenter)), wdCellAlignVerticalCenter)
    End If

    ' Borders
    ApplyBorderSide tbl, wdBorderTop, "Top"
    ApplyBorderSide tbl, wdBorderBottom, "Bottom"
    ApplyBorderSide tbl, wdBorderLeft, "Left"
    ApplyBorderSide tbl, wdBorderRight, "Right"
    ApplyBorderSide tbl, wdBorderHorizontal, "InsideH"
    ApplyBorderSide tbl, wdBorderVertical, "InsideV"
    On Error GoTo 0
End Sub

Private Sub ApplyBorderSide(ByVal tbl As Table, ByVal bType As Long, ByVal prefix As String)
    On Error Resume Next
    Dim st As Long
    st = ParseLng(FmtLoad("TblBorder" & prefix & "Style", CStr(wdLineStyleNone)), wdLineStyleNone)
    tbl.Borders(bType).LineStyle = st
    If st <> wdLineStyleNone Then
        tbl.Borders(bType).LineWidth = ParseLng(FmtLoad("TblBorder" & prefix & "Width", CStr(wdLineWidth050pt)), wdLineWidth050pt)
        tbl.Borders(bType).Color = ParseLng(FmtLoad("TblBorder" & prefix & "Color", CStr(wdColorAutomatic)), wdColorAutomatic)
    End If
    On Error GoTo 0
End Sub
