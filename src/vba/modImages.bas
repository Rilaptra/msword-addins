Attribute VB_Name = "modImages"
Option Explicit

' ==============================================================================
'  ERZYSH IMAGE FORMAT PAINTER SUITE
'  Copy & paste image formatting (Alignment, Indent, Lock-Aspect Width/Height,
'  and Wrap Text) via Ribbon, Mod Menu HUD, or smart Ctrl+Shift+I hotkey.
' ==============================================================================

Private Const IMG_MSO_TRUE As Long = -1
Private Const IMG_SETTINGS_SECTION As String = "ImageFormat"
Private Const IMG_INDENT_TOLERANCE As Single = 0.05

' ==============================================================================
' 1. PUBLIC ENTRYPOINTS
' ==============================================================================
Public Sub CopyFormatGambar()
    If Documents.Count = 0 Then Exit Sub

    Dim srcInline As InlineShape
    Dim srcShape As Shape
    If Not GetSourceImage(srcInline, srcShape) Then
        MsgBox "Tidak ditemukan gambar pada seleksi, blok, atau baris saat ini!" & vbCrLf & vbCrLf & _
               "Klik gambar atau letakkan kursor di baris yang berisi gambar, lalu jalankan Copy Format Gambar lagi.", _
               vbExclamation, "Copy Format Gambar"
        Exit Sub
    End If

    Dim wPt As Single
    Dim hPt As Single
    Dim wrapTypeVal As Long
    Dim wrapSideVal As Long
    Dim distTopPt As Single
    Dim distBottomPt As Single
    Dim distLeftPt As Single
    Dim distRightPt As Single
    Dim paraAlignVal As Long
    Dim leftIndPt As Single
    Dim rightIndPt As Single
    Dim firstIndPt As Single
    Dim wasFloating As String
    Dim relHorizVal As Long
    Dim shapeLeftPt As Single
    Dim anchorPara As Paragraph

    On Error Resume Next
    If Not srcShape Is Nothing Then
        wPt = srcShape.Width
        hPt = srcShape.Height
        wrapTypeVal = NormalizeWrapType(srcShape.WrapFormat.Type)
        wrapSideVal = srcShape.WrapFormat.Side
        distTopPt = srcShape.WrapFormat.DistanceTop
        distBottomPt = srcShape.WrapFormat.DistanceBottom
        distLeftPt = srcShape.WrapFormat.DistanceLeft
        distRightPt = srcShape.WrapFormat.DistanceRight
        wasFloating = "1"
        relHorizVal = srcShape.RelativeHorizontalPosition
        shapeLeftPt = srcShape.Left
        Set anchorPara = srcShape.Anchor.Paragraphs(1)
    Else
        wPt = srcInline.Width
        hPt = srcInline.Height
        wrapTypeVal = wdWrapInline
        wrapSideVal = wdWrapBoth
        distTopPt = 0!
        distBottomPt = 0!
        distLeftPt = 0!
        distRightPt = 0!
        wasFloating = "0"
        relHorizVal = wdRelativeHorizontalPositionColumn
        shapeLeftPt = 0!
        Set anchorPara = srcInline.Range.Paragraphs(1)
    End If

    paraAlignVal = wdAlignParagraphCenter
    leftIndPt = 0!
    rightIndPt = 0!
    firstIndPt = 0!
    If Not anchorPara Is Nothing Then
        paraAlignVal = anchorPara.Format.Alignment
        leftIndPt = anchorPara.Format.LeftIndent
        rightIndPt = anchorPara.Format.RightIndent
        firstIndPt = anchorPara.Format.FirstLineIndent
    End If
    On Error GoTo 0

    Dim chosenMode As String
    chosenMode = UCase$(Trim$(GetSettingCached(IMG_SETTINGS_SECTION, "SizeMode", "W")))
    If chosenMode <> "W" And chosenMode <> "H" And chosenMode <> "N" Then chosenMode = "W"

    If Not isSilentExecution And Not isRepeatExecution Then
        If Not PromptSizeModeSelection(wPt, hPt, paraAlignVal, leftIndPt, firstIndPt, rightIndPt, wrapTypeVal, chosenMode, wPt, hPt) Then
            Exit Sub
        End If
    End If

    SaveSettingCached IMG_SETTINGS_SECTION, "HasData", "1"
    SaveSettingCached IMG_SETTINGS_SECTION, "SizeMode", chosenMode
    SaveSettingCached IMG_SETTINGS_SECTION, "WidthPt", FmtNum(wPt)
    SaveSettingCached IMG_SETTINGS_SECTION, "HeightPt", FmtNum(hPt)
    SaveSettingCached IMG_SETTINGS_SECTION, "WrapType", CStr(wrapTypeVal)
    SaveSettingCached IMG_SETTINGS_SECTION, "WrapSide", CStr(wrapSideVal)
    SaveSettingCached IMG_SETTINGS_SECTION, "DistTop", FmtNum(distTopPt)
    SaveSettingCached IMG_SETTINGS_SECTION, "DistBottom", FmtNum(distBottomPt)
    SaveSettingCached IMG_SETTINGS_SECTION, "DistLeft", FmtNum(distLeftPt)
    SaveSettingCached IMG_SETTINGS_SECTION, "DistRight", FmtNum(distRightPt)
    SaveSettingCached IMG_SETTINGS_SECTION, "ParaAlign", CStr(paraAlignVal)
    SaveSettingCached IMG_SETTINGS_SECTION, "LeftIndent", FmtNum(leftIndPt)
    SaveSettingCached IMG_SETTINGS_SECTION, "RightIndent", FmtNum(rightIndPt)
    SaveSettingCached IMG_SETTINGS_SECTION, "FirstLineIndent", FmtNum(firstIndPt)
    SaveSettingCached IMG_SETTINGS_SECTION, "SourceWasFloating", wasFloating
    SaveSettingCached IMG_SETTINGS_SECTION, "RelHorizPos", CStr(relHorizVal)
    SaveSettingCached IMG_SETTINGS_SECTION, "ShapeLeft", FmtNum(shapeLeftPt)

    CatatMacroTerakhir "CopyFormatGambar"

    If Not isSilentExecution Then
        MsgBox "FORMAT GAMBAR BERHASIL DISALIN!" & vbCrLf & vbCrLf & _
               ChrW(8226) & " Alignment   : " & ParaAlignLabel(paraAlignVal) & vbCrLf & _
               ChrW(8226) & " Indentasi   : L=" & PtsToCmStr(leftIndPt) & " cm | FL=" & PtsToCmStr(firstIndPt) & " cm | R=" & PtsToCmStr(rightIndPt) & " cm" & vbCrLf & _
               ChrW(8226) & " Wrap Text   : " & WrapTypeLabel(wrapTypeVal) & vbCrLf & _
               ChrW(8226) & " Mode Ukuran : " & SizeModeLabel(chosenMode, wPt, hPt) & vbCrLf & vbCrLf & _
               "Seleksi/blok gambar lain (atau letakkan kursor di barisnya) lalu tekan Ctrl + Shift + I untuk Paste Format.", _
               vbInformation, "Copy Format Gambar"
    End If
End Sub

Public Sub AturModeUkuranGambar()
    If GetSettingCached(IMG_SETTINGS_SECTION, "HasData", "0") <> "1" Then
        MsgBox "Belum ada format gambar yang disalin!" & vbCrLf & _
               "Jalankan 'Copy Format Gambar' terlebih dahulu pada gambar sumber.", _
               vbExclamation, "Mode Ukuran Gambar"
        Exit Sub
    End If

    Dim wPt As Single
    Dim hPt As Single
    Dim paraAlignVal As Long
    Dim leftIndPt As Single
    Dim firstIndPt As Single
    Dim rightIndPt As Single
    Dim wrapTypeVal As Long
    Dim chosenMode As String

    wPt = ParseNum(GetSettingCached(IMG_SETTINGS_SECTION, "WidthPt", "0"), 0!)
    hPt = ParseNum(GetSettingCached(IMG_SETTINGS_SECTION, "HeightPt", "0"), 0!)
    paraAlignVal = CLng(Val(GetSettingCached(IMG_SETTINGS_SECTION, "ParaAlign", CStr(wdAlignParagraphCenter))))
    leftIndPt = ParseNum(GetSettingCached(IMG_SETTINGS_SECTION, "LeftIndent", "0"), 0!)
    firstIndPt = ParseNum(GetSettingCached(IMG_SETTINGS_SECTION, "FirstLineIndent", "0"), 0!)
    rightIndPt = ParseNum(GetSettingCached(IMG_SETTINGS_SECTION, "RightIndent", "0"), 0!)
    wrapTypeVal = CLng(Val(GetSettingCached(IMG_SETTINGS_SECTION, "WrapType", CStr(wdWrapInline))))
    chosenMode = UCase$(Trim$(GetSettingCached(IMG_SETTINGS_SECTION, "SizeMode", "W")))

    If Not PromptSizeModeSelection(wPt, hPt, paraAlignVal, leftIndPt, firstIndPt, rightIndPt, wrapTypeVal, chosenMode, wPt, hPt) Then
        Exit Sub
    End If

    SaveSettingCached IMG_SETTINGS_SECTION, "SizeMode", chosenMode
    SaveSettingCached IMG_SETTINGS_SECTION, "WidthPt", FmtNum(wPt)
    SaveSettingCached IMG_SETTINGS_SECTION, "HeightPt", FmtNum(hPt)

    If Not isSilentExecution Then
        MsgBox "Mode ukuran gambar diperbarui:" & vbCrLf & SizeModeLabel(chosenMode, wPt, hPt), _
               vbInformation, "Mode Ukuran Gambar"
    End If
End Sub

Public Sub PasteFormatGambar()
    If Documents.Count = 0 Then Exit Sub

    If GetSettingCached(IMG_SETTINGS_SECTION, "HasData", "0") <> "1" Then
        If Not isSilentExecution Then
            MsgBox "Belum ada format gambar yang disalin!" & vbCrLf & _
                   "Pilih gambar sumber lalu tekan Ctrl + Shift + P (atau klik 'Copy Format Gambar' di tab ERZYSH TOOLS) terlebih dahulu.", _
                   vbExclamation, "Paste Format Gambar"
        End If
        Exit Sub
    End If

    Dim targetInlines As New Collection
    Dim targetShapes As New Collection
    CollectTargetImages targetInlines, targetShapes

    If targetInlines.Count = 0 And targetShapes.Count = 0 Then
        If Not isSilentExecution Then
            MsgBox "Tidak ditemukan gambar pada seleksi, blok, atau baris saat ini!", _
                   vbExclamation, "Paste Format Gambar"
        End If
        Exit Sub
    End If

    CatatMacroTerakhir "PasteFormatGambar"

    Dim sizeMode As String
    Dim widthPt As Single
    Dim heightPt As Single
    Dim wrapTypeVal As Long
    Dim wrapSideVal As Long
    Dim distTopPt As Single
    Dim distBottomPt As Single
    Dim distLeftPt As Single
    Dim distRightPt As Single
    Dim paraAlignVal As Long
    Dim leftIndPt As Single
    Dim rightIndPt As Single
    Dim firstIndPt As Single
    Dim wasFloating As Boolean
    Dim relHorizVal As Long
    Dim shapeLeftPt As Single

    sizeMode = UCase$(Trim$(GetSettingCached(IMG_SETTINGS_SECTION, "SizeMode", "W")))
    If sizeMode <> "W" And sizeMode <> "H" And sizeMode <> "N" Then sizeMode = "W"
    widthPt = ParseNum(GetSettingCached(IMG_SETTINGS_SECTION, "WidthPt", "0"), 0!)
    heightPt = ParseNum(GetSettingCached(IMG_SETTINGS_SECTION, "HeightPt", "0"), 0!)
    wrapTypeVal = NormalizeWrapType(CLng(Val(GetSettingCached(IMG_SETTINGS_SECTION, "WrapType", CStr(wdWrapInline)))))
    wrapSideVal = CLng(Val(GetSettingCached(IMG_SETTINGS_SECTION, "WrapSide", CStr(wdWrapBoth))))
    distTopPt = ParseNum(GetSettingCached(IMG_SETTINGS_SECTION, "DistTop", "0"), 0!)
    distBottomPt = ParseNum(GetSettingCached(IMG_SETTINGS_SECTION, "DistBottom", "0"), 0!)
    distLeftPt = ParseNum(GetSettingCached(IMG_SETTINGS_SECTION, "DistLeft", "0"), 0!)
    distRightPt = ParseNum(GetSettingCached(IMG_SETTINGS_SECTION, "DistRight", "0"), 0!)
    paraAlignVal = CLng(Val(GetSettingCached(IMG_SETTINGS_SECTION, "ParaAlign", CStr(wdAlignParagraphCenter))))
    leftIndPt = ParseNum(GetSettingCached(IMG_SETTINGS_SECTION, "LeftIndent", "0"), 0!)
    rightIndPt = ParseNum(GetSettingCached(IMG_SETTINGS_SECTION, "RightIndent", "0"), 0!)
    firstIndPt = ParseNum(GetSettingCached(IMG_SETTINGS_SECTION, "FirstLineIndent", "0"), 0!)
    wasFloating = (GetSettingCached(IMG_SETTINGS_SECTION, "SourceWasFloating", "0") = "1")
    relHorizVal = CLng(Val(GetSettingCached(IMG_SETTINGS_SECTION, "RelHorizPos", CStr(wdRelativeHorizontalPositionColumn))))
    shapeLeftPt = ParseNum(GetSettingCached(IMG_SETTINGS_SECTION, "ShapeLeft", "0"), 0!)

    Dim ownUndo As Boolean
    Dim appliedCount As Long
    Dim errNum As Long
    Dim errDesc As String
    Dim idx As Long
    Dim curIls As InlineShape
    Dim curShp As Shape
    Dim resIls As InlineShape
    Dim resShp As Shape

    ownUndo = BeginUndoGroup("Paste Format Gambar")
    BeginFastMode True, "Menerapkan format gambar..."
    On Error GoTo CleanUpPaste

    ' 1. Process InlineShapes
    For idx = 1 To targetInlines.Count
        Set curIls = targetInlines(idx)
        If wrapTypeVal = wdWrapInline Then
            ApplySizeWithLockAspect curIls, sizeMode, widthPt, heightPt
            On Error Resume Next
            If curIls.Range.Paragraphs.Count > 0 Then
                ApplyParagraphImageFormat curIls.Range.Paragraphs(1).Format, paraAlignVal, leftIndPt, rightIndPt, firstIndPt
            End If
            On Error GoTo CleanUpPaste
            appliedCount = appliedCount + 1
        Else
            On Error Resume Next
            If curIls.Range.Paragraphs.Count > 0 Then
                ApplyParagraphImageFormat curIls.Range.Paragraphs(1).Format, paraAlignVal, leftIndPt, rightIndPt, firstIndPt
            End If
            Set resShp = Nothing
            Set resShp = curIls.ConvertToShape
            If Not resShp Is Nothing Then
                ApplyFloatingImageProperties resShp, sizeMode, widthPt, heightPt, wrapTypeVal, wrapSideVal, _
                                             distTopPt, distBottomPt, distLeftPt, distRightPt, _
                                             paraAlignVal, leftIndPt, rightIndPt, firstIndPt, _
                                             wasFloating, relHorizVal, shapeLeftPt
                appliedCount = appliedCount + 1
            End If
            Err.Clear
            On Error GoTo CleanUpPaste
        End If
    Next idx

    ' 2. Process Floating Shapes
    For idx = 1 To targetShapes.Count
        Set curShp = targetShapes(idx)
        If wrapTypeVal = wdWrapInline Then
            On Error Resume Next
            Set resIls = Nothing
            Set resIls = curShp.ConvertToInlineShape
            If Not resIls Is Nothing Then
                ApplySizeWithLockAspect resIls, sizeMode, widthPt, heightPt
                If resIls.Range.Paragraphs.Count > 0 Then
                    ApplyParagraphImageFormat resIls.Range.Paragraphs(1).Format, paraAlignVal, leftIndPt, rightIndPt, firstIndPt
                End If
                appliedCount = appliedCount + 1
            End If
            Err.Clear
            On Error GoTo CleanUpPaste
        Else
            On Error Resume Next
            ApplyFloatingImageProperties curShp, sizeMode, widthPt, heightPt, wrapTypeVal, wrapSideVal, _
                                         distTopPt, distBottomPt, distLeftPt, distRightPt, _
                                         paraAlignVal, leftIndPt, rightIndPt, firstIndPt, _
                                         wasFloating, relHorizVal, shapeLeftPt
            appliedCount = appliedCount + 1
            Err.Clear
            On Error GoTo CleanUpPaste
        End If
    Next idx

CleanUpPaste:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    EndFastMode
    EndUndoGroup ownUndo
    If errNum = 0 And appliedCount > 0 And Not isBatchRepeatExecution Then
        Application.StatusBar = "Erzysh: Format gambar diterapkan ke " & CStr(appliedCount) & _
                                " gambar (" & WrapTypeLabel(wrapTypeVal) & ", " & SizeModeLabel(sizeMode, widthPt, heightPt) & ")"
    End If
    On Error GoTo 0

    If errNum <> 0 And Not isSilentExecution Then
        MsgBox "Gagal menerapkan format gambar: " & errDesc, vbExclamation, "Paste Format Gambar"
    End If
End Sub

Public Sub SmartIndentOrPasteImageFormat()
    If Documents.Count = 0 Then Exit Sub

    If IsSelectionTargetingImages() Then
        PasteFormatGambar
    Else
        FormatIndentasiPintar
    End If
End Sub

' ==============================================================================
' 2. SELECTION & IMAGE DETECTION HELPERS
' ==============================================================================
Private Function IsSelectionTargetingImages() As Boolean
    On Error GoTo NotImageTarget

    If Selection.Type = wdSelectionShape Or Selection.Type = wdSelectionInlineShape Then
        IsSelectionTargetingImages = True
        Exit Function
    End If

    If Selection.ShapeRange.Count > 0 Then
        IsSelectionTargetingImages = True
        Exit Function
    End If

    If Selection.InlineShapes.Count > 0 Then
        ' Direct selection covering inline shape(s) with no real text
        If HasNoRealText(Selection.Range.Text) Then
            IsSelectionTargetingImages = True
            Exit Function
        End If
    End If

    Dim firstP As Paragraph
    Set firstP = Selection.Paragraphs(1)

    If Selection.Type = wdSelectionIP Then
        If firstP.Range.InlineShapes.Count > 0 Then
            IsSelectionTargetingImages = True
            Exit Function
        End If
        If firstP.Range.ShapeRange.Count > 0 And HasNoRealText(firstP.Range.Text) Then
            IsSelectionTargetingImages = True
            Exit Function
        End If
        Exit Function
    End If

    Dim hasImg As Boolean
    Dim p As Paragraph
    Dim pTxt As String
    For Each p In Selection.Paragraphs
        pTxt = p.Range.Text
        If p.Range.InlineShapes.Count > 0 Or p.Range.ShapeRange.Count > 0 Then
            hasImg = True
            If Not HasNoRealText(pTxt) Then
                IsSelectionTargetingImages = False
                Exit Function
            End If
        ElseIf Not HasNoRealText(pTxt) Then
            IsSelectionTargetingImages = False
            Exit Function
        End If
    Next p

    IsSelectionTargetingImages = hasImg
    Exit Function

NotImageTarget:
    IsSelectionTargetingImages = False
End Function

Private Function GetSourceImage(ByRef outInline As InlineShape, ByRef outShape As Shape) As Boolean
    On Error Resume Next
    Set outInline = Nothing
    Set outShape = Nothing

    If Selection.Type = wdSelectionShape Or Selection.ShapeRange.Count > 0 Then
        Set outShape = Selection.ShapeRange(1)
        If Not outShape Is Nothing Then
            GetSourceImage = True
            Exit Function
        End If
    End If

    If Selection.Type = wdSelectionInlineShape Or Selection.InlineShapes.Count > 0 Then
        Set outInline = Selection.InlineShapes(1)
        If Not outInline Is Nothing Then
            GetSourceImage = True
            Exit Function
        End If
    End If

    Dim firstP As Paragraph
    Set firstP = Selection.Paragraphs(1)
    If Not firstP Is Nothing Then
        If firstP.Range.InlineShapes.Count > 0 Then
            Set outInline = firstP.Range.InlineShapes(1)
            GetSourceImage = True
            Exit Function
        End If
        If firstP.Range.ShapeRange.Count > 0 Then
            Set outShape = firstP.Range.ShapeRange(1)
            GetSourceImage = True
            Exit Function
        End If
    End If

    Dim p As Paragraph
    For Each p In Selection.Range.Paragraphs
        If p.Range.InlineShapes.Count > 0 Then
            Set outInline = p.Range.InlineShapes(1)
            GetSourceImage = True
            Exit Function
        End If
        If p.Range.ShapeRange.Count > 0 Then
            Set outShape = p.Range.ShapeRange(1)
            GetSourceImage = True
            Exit Function
        End If
    Next p
    On Error GoTo 0
End Function

Private Sub CollectTargetImages(ByVal targetInlines As Collection, ByVal targetShapes As Collection)
    On Error Resume Next
    Dim inlineSeen As Object
    Dim shapeSeen As Object
    Set inlineSeen = CreateObject("Scripting.Dictionary")
    Set shapeSeen = CreateObject("Scripting.Dictionary")

    Dim ils As InlineShape
    Dim shp As Shape
    Dim p As Paragraph

    If isBatchRepeatExecution Then
        For Each ils In Selection.Range.InlineShapes
            AddInlineUnique ils, targetInlines, inlineSeen
        Next ils
        For Each shp In Selection.Range.ShapeRange
            AddShapeUnique shp, targetShapes, shapeSeen
        Next shp
    ElseIf Selection.Type = wdSelectionShape Or Selection.ShapeRange.Count > 0 Then
        For Each shp In Selection.ShapeRange
            AddShapeUnique shp, targetShapes, shapeSeen
        Next shp
    ElseIf Selection.Type = wdSelectionInlineShape Or Selection.InlineShapes.Count > 0 Then
        For Each ils In Selection.InlineShapes
            AddInlineUnique ils, targetInlines, inlineSeen
        Next ils
        For Each shp In Selection.Range.ShapeRange
            AddShapeUnique shp, targetShapes, shapeSeen
        Next shp
    Else
        For Each p In Selection.Paragraphs
            For Each ils In p.Range.InlineShapes
                AddInlineUnique ils, targetInlines, inlineSeen
            Next ils
            For Each shp In p.Range.ShapeRange
                AddShapeUnique shp, targetShapes, shapeSeen
            Next shp
        Next p
    End If
    On Error GoTo 0
End Sub

Private Sub AddInlineUnique(ByVal ils As InlineShape, ByVal col As Collection, ByVal seen As Object)
    On Error Resume Next
    If ils Is Nothing Then Exit Sub
    Dim key As String
    key = CStr(ils.Range.Start) & ":" & CStr(ils.Range.End)
    If Not seen Is Nothing Then
        If seen.Exists(key) Then Exit Sub
        seen(key) = True
    End If
    col.Add ils
    On Error GoTo 0
End Sub

Private Sub AddShapeUnique(ByVal shp As Shape, ByVal col As Collection, ByVal seen As Object)
    On Error Resume Next
    If shp Is Nothing Then Exit Sub
    Dim key As String
    key = CStr(shp.ID)
    If Not seen Is Nothing Then
        If seen.Exists(key) Then Exit Sub
        seen(key) = True
    End If
    col.Add shp
    On Error GoTo 0
End Sub

' ==============================================================================
' 3. FORMATTING HELPERS (LOCK ASPECT RATIO FIRST!)
' ==============================================================================
Private Sub ApplySizeWithLockAspect(ByVal targetObj As Object, ByVal modeKey As String, ByVal widthPt As Single, ByVal heightPt As Single)
    On Error Resume Next
    If targetObj Is Nothing Then Exit Sub
    ' Lock aspect ratio BEFORE resizing so Word scales proportionally without stretching
    targetObj.LockAspectRatio = IMG_MSO_TRUE
    If modeKey = "W" And widthPt > 0! Then
        targetObj.Width = widthPt
    ElseIf modeKey = "H" And heightPt > 0! Then
        targetObj.Height = heightPt
    End If
    On Error GoTo 0
End Sub

Private Sub ApplyParagraphImageFormat(ByVal paraFmt As ParagraphFormat, ByVal alignVal As Long, _
                                      ByVal leftIndPt As Single, ByVal rightIndPt As Single, ByVal firstIndPt As Single)
    On Error Resume Next
    If paraFmt Is Nothing Then Exit Sub
    With paraFmt
        If .CharacterUnitLeftIndent <> 0 Then .CharacterUnitLeftIndent = 0
        If .CharacterUnitRightIndent <> 0 Then .CharacterUnitRightIndent = 0
        If .CharacterUnitFirstLineIndent <> 0 Then .CharacterUnitFirstLineIndent = 0
        If .Alignment <> alignVal Then .Alignment = alignVal
        If Abs(.LeftIndent - leftIndPt) > IMG_INDENT_TOLERANCE Then .LeftIndent = leftIndPt
        If Abs(.RightIndent - rightIndPt) > IMG_INDENT_TOLERANCE Then .RightIndent = rightIndPt
        If Abs(.FirstLineIndent - firstIndPt) > IMG_INDENT_TOLERANCE Then .FirstLineIndent = firstIndPt
    End With
    On Error GoTo 0
End Sub

Private Sub ApplyFloatingImageProperties(ByVal shp As Shape, ByVal sizeMode As String, ByVal widthPt As Single, ByVal heightPt As Single, _
                                         ByVal wrapTypeVal As Long, ByVal wrapSideVal As Long, _
                                         ByVal distTopPt As Single, ByVal distBottomPt As Single, _
                                         ByVal distLeftPt As Single, ByVal distRightPt As Single, _
                                         ByVal paraAlignVal As Long, ByVal leftIndPt As Single, _
                                         ByVal rightIndPt As Single, ByVal firstIndPt As Single, _
                                         ByVal wasFloating As Boolean, ByVal relHorizVal As Long, ByVal shapeLeftPt As Single)
    On Error Resume Next
    ApplySizeWithLockAspect shp, sizeMode, widthPt, heightPt

    With shp.WrapFormat
        .Type = wrapTypeVal
        .Side = wrapSideVal
        .DistanceTop = distTopPt
        .DistanceBottom = distBottomPt
        .DistanceLeft = distLeftPt
        .DistanceRight = distRightPt
    End With

    If shp.Anchor.Paragraphs.Count > 0 Then
        ApplyParagraphImageFormat shp.Anchor.Paragraphs(1).Format, paraAlignVal, leftIndPt, rightIndPt, firstIndPt
    End If

    If wasFloating Then
        shp.RelativeHorizontalPosition = relHorizVal
        shp.Left = shapeLeftPt
    End If
    On Error GoTo 0
End Sub

' ==============================================================================
' 4. PROMPT & VALUE FORMAT HELPERS
' ==============================================================================
Private Function PromptSizeModeSelection(ByVal wPt As Single, ByVal hPt As Single, ByVal alignVal As Long, _
                                         ByVal leftIndPt As Single, ByVal firstIndPt As Single, ByVal rightIndPt As Single, _
                                         ByVal wrapVal As Long, ByRef outMode As String, _
                                         ByRef outWidthPt As Single, ByRef outHeightPt As Single) As Boolean
    Dim defaultMode As String
    defaultMode = outMode
    If defaultMode <> "W" And defaultMode <> "H" And defaultMode <> "N" Then defaultMode = "W"

    Dim promptMsg As String
    promptMsg = "=== COPY FORMAT GAMBAR ===" & vbCrLf & _
                "Alignment : " & ParaAlignLabel(alignVal) & vbCrLf & _
                "Indentasi : L=" & PtsToCmStr(leftIndPt) & " cm | FL=" & PtsToCmStr(firstIndPt) & " cm | R=" & PtsToCmStr(rightIndPt) & " cm" & vbCrLf & _
                "Wrap Text : " & WrapTypeLabel(wrapVal) & vbCrLf & _
                "Ukuran    : " & PtsToCmStr(wPt) & " cm (W) x " & PtsToCmStr(hPt) & " cm (H)" & vbCrLf & vbCrLf & _
                "Pilih mode dimensi saat Paste (Lock Aspect Ratio ON otomatis):" & vbCrLf & _
                "  W = Samakan Lebar / Width (" & PtsToCmStr(wPt) & " cm, tinggi proporsional)" & vbCrLf & _
                "  H = Samakan Tinggi / Height (" & PtsToCmStr(hPt) & " cm, lebar proporsional)" & vbCrLf & _
                "  N = Jangan ubah ukuran (hanya Alignment, Indent & Wrap Text)" & vbCrLf & _
                "  Atau ketik custom cm: W=12  atau  H=8"

    Dim rawInp As String
    rawInp = InputBox(promptMsg, "Pilih Dimensi Format Gambar", defaultMode)
    If StrPtr(rawInp) = 0 Then
        PromptSizeModeSelection = False
        Exit Function
    End If

    Dim u As String
    u = UCase$(Trim$(rawInp))
    If Len(u) = 0 Then u = defaultMode

    Dim cmVal As Single
    If Left$(u, 2) = "W=" Then
        cmVal = ParseNum(Mid$(u, 3), 0!)
        If cmVal <= 0! Or cmVal > 55! Then
            MsgBox "Nilai Width harus antara 0.1 s/d 55 cm!", vbExclamation, "Input Tidak Valid"
            PromptSizeModeSelection = False
            Exit Function
        End If
        outMode = "W"
        outWidthPt = CentimetersToPoints(cmVal)
        outHeightPt = hPt
        PromptSizeModeSelection = True
        Exit Function
    ElseIf Left$(u, 2) = "H=" Then
        cmVal = ParseNum(Mid$(u, 3), 0!)
        If cmVal <= 0! Or cmVal > 55! Then
            MsgBox "Nilai Height harus antara 0.1 s/d 55 cm!", vbExclamation, "Input Tidak Valid"
            PromptSizeModeSelection = False
            Exit Function
        End If
        outMode = "H"
        outWidthPt = wPt
        outHeightPt = CentimetersToPoints(cmVal)
        PromptSizeModeSelection = True
        Exit Function
    End If

    Select Case u
        Case "W", "H", "N"
            outMode = u
            outWidthPt = wPt
            outHeightPt = hPt
            PromptSizeModeSelection = True
        Case Else
            MsgBox "Pilihan tidak valid! Ketik W, H, N, atau W=12 / H=8.", vbExclamation, "Input Tidak Valid"
            PromptSizeModeSelection = False
    End Select
End Function

Private Function NormalizeWrapType(ByVal wType As Long) As Long
    Select Case wType
        Case wdWrapInline, wdWrapSquare, wdWrapTight, wdWrapThrough, wdWrapTopBottom, wdWrapBehind, wdWrapFront
            NormalizeWrapType = wType
        Case Else
            NormalizeWrapType = wdWrapInline
    End Select
End Function

Private Function WrapTypeLabel(ByVal wType As Long) As String
    Select Case wType
        Case wdWrapInline: WrapTypeLabel = "In Line with Text"
        Case wdWrapSquare: WrapTypeLabel = "Square"
        Case wdWrapTight: WrapTypeLabel = "Tight"
        Case wdWrapThrough: WrapTypeLabel = "Through"
        Case wdWrapTopBottom: WrapTypeLabel = "Top and Bottom"
        Case wdWrapBehind: WrapTypeLabel = "Behind Text"
        Case wdWrapFront: WrapTypeLabel = "In Front of Text"
        Case Else: WrapTypeLabel = "Wrap (" & CStr(wType) & ")"
    End Select
End Function

Private Function ParaAlignLabel(ByVal alignVal As Long) As String
    Select Case alignVal
        Case wdAlignParagraphLeft: ParaAlignLabel = "Left"
        Case wdAlignParagraphCenter: ParaAlignLabel = "Center"
        Case wdAlignParagraphRight: ParaAlignLabel = "Right"
        Case wdAlignParagraphJustify: ParaAlignLabel = "Justify"
        Case Else: ParaAlignLabel = "Align(" & CStr(alignVal) & ")"
    End Select
End Function

Private Function SizeModeLabel(ByVal modeKey As String, ByVal wPt As Single, ByVal hPt As Single) As String
    Select Case UCase$(modeKey)
        Case "W": SizeModeLabel = "Width = " & PtsToCmStr(wPt) & " cm (Lock Aspect Ratio)"
        Case "H": SizeModeLabel = "Height = " & PtsToCmStr(hPt) & " cm (Lock Aspect Ratio)"
        Case Else: SizeModeLabel = "Ukuran Asli (Tanpa Resize)"
    End Select
End Function

Private Function HasNoRealText(ByVal txt As String) As Boolean
    Dim i As Long
    Dim code As Long
    For i = 1 To Len(txt)
        code = AscW(Mid$(txt, i, 1))
        Select Case code
            Case 1, 7, 9, 10, 11, 13, 32, 160
                ' Inline shape placeholder / cell mark / tab / breaks / whitespace
            Case Else
                HasNoRealText = False
                Exit Function
        End Select
    Next i
    HasNoRealText = True
End Function

Private Function FmtNum(ByVal v As Single) As String
    FmtNum = Replace(CStr(v), ",", ".")
End Function

Private Function ParseNum(ByVal s As String, Optional ByVal fallback As Single = 0!) As Single
    Dim cleaned As String
    cleaned = Replace(Trim$(s), ",", ".")
    If Len(cleaned) = 0 Then
        ParseNum = fallback
    ElseIf IsNumeric(cleaned) Then
        ParseNum = CSng(Val(cleaned))
    Else
        ParseNum = fallback
    End If
End Function

Private Function PtsToCmStr(ByVal pts As Single) As String
    PtsToCmStr = Format$(PointsToCentimeters(pts), "0.00")
End Function
