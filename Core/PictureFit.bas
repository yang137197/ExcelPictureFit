Attribute VB_Name = "PictureFitV2"
Option Explicit

' Excel PictureFit v0.3.2. Windows Excel 2016+ target.
' Native copy/paste is untouched. Auto correction is limited to tracked pictures.
Private Const PREFIX As String = "PF2_"
Private Const PAD As Double = 1.5
Private Const MAX_CONVERT As Long = 1000
Private Busy As Boolean
Private Const AUTO_INTERVAL As Long = 3
Private Const AUTO_MAX_SHAPES As Long = 1000
Private Const AUTO_MAX_PICTURES As Long = 500
Private Const GEOM_EPS As Double = 0.5
Private Const DIM_EPS As Double = 0.05
Private SessionStarted As Boolean
Private AutoEnabled As Boolean
Private EventSink As PictureFitAppEvents
Private AutoSheet As Worksheet
Private AutoCache As Object
Private AutoStatus As Long
Private TimerPending As Boolean
Private TimerAt As Date
Private RibbonRef As Office.IRibbonUI

#If VBA7 Then
Private Declare PtrSafe Function IsClipboardFormatAvailable Lib "user32" (ByVal wFormat As Long) As Long
Private Declare PtrSafe Function RegisterClipboardFormatW Lib "user32" (ByVal lpString As LongPtr) As Long
#Else
Private Declare Function IsClipboardFormatAvailable Lib "user32" (ByVal wFormat As Long) As Long
Private Declare Function RegisterClipboardFormatW Lib "user32" (ByVal lpString As Long) As Long
#End If

Private Function Qualified(ByVal proc As String) As String
    Qualified = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & proc
End Function

Public Function PF2_Ping() As String
    PF2_Ping = "0.3.2"
End Function

Public Sub Auto_Open()
    StartSession
End Sub

Public Sub Auto_Add()
    StartSession
End Sub

Public Sub Auto_Close()
    EndSession
End Sub

Public Sub Auto_Remove()
    EndSession
End Sub

Private Sub StartSession()
    If SessionStarted Then Exit Sub
    SessionStarted = True
    AutoEnabled = True
    On Error Resume Next
    Set EventSink = New PictureFitAppEvents
    EventSink.Attach Application
    PF2_TrackActive True
    On Error GoTo 0
End Sub

Private Sub EndSession()
    AutoEnabled = False
    StopTracking
    On Error Resume Next
    If Not EventSink Is Nothing Then EventSink.Detach
    Set EventSink = Nothing
    Set RibbonRef = Nothing
    SessionStarted = False
    On Error GoTo 0
End Sub

' Ribbon callbacks. The ribbon itself is added by the local installer.
Public Sub PF2_RibbonLoad(ByVal ribbon As Office.IRibbonUI)
    On Error GoTo Failed
    Set RibbonRef = ribbon
    StartSession
    Exit Sub
Failed:
    RibbonError "PF2_RibbonLoad", Err.Number, Err.Description, Err.Source
End Sub
Public Function PF2_AutoIsEnabled() As Boolean
    If SessionStarted Then
        PF2_AutoIsEnabled = AutoEnabled
    Else
        PF2_AutoIsEnabled = True
    End If
End Function

Public Function PF2_AutoCaption() As String
    If PF2_AutoIsEnabled() Then
        PF2_AutoCaption = ZH("5DF2 5F00 542F")
    Else
        PF2_AutoCaption = ZH("5DF2 5173 95ED")
    End If
End Function

Public Sub PF2_RibbonAutoState(ByVal control As Office.IRibbonControl, ByRef returnedVal As Variant)
    returnedVal = PF2_AutoIsEnabled()
End Sub

Public Sub PF2_RibbonAutoGroupLabel(ByVal control As Office.IRibbonControl, ByRef returnedVal As Variant)
    returnedVal = ZH("FF08 9ED8 8BA4 5F00 542F FF09") & " | " & PF2_AutoCaption()
End Sub

Private Sub PF2_RefreshUI()
    On Error Resume Next
    If Not RibbonRef Is Nothing Then
        RibbonRef.InvalidateControl "PF2Auto"
        RibbonRef.InvalidateControl "PF2AutoGroup"
    End If
    On Error GoTo 0
End Sub

Public Sub PF2_SetAuto(ByVal enabled As Boolean)
    Dim n As Long, d As String, src As String
    On Error GoTo Failed
    StartSession
    AutoEnabled = enabled
    If AutoEnabled Then
        PF2_TrackActive True
    Else
        StopTracking
    End If
    PF2_RefreshUI
    Exit Sub
Failed:
    n = Err.Number: d = Err.Description: src = Err.Source
    PF2_RefreshUI
    RibbonError "PF2_SetAuto", n, d, src
End Sub

Public Sub PF2_RibbonAutoToggle(ByVal control As Office.IRibbonControl, ByVal pressed As Boolean)
    PF2_SetAuto pressed
End Sub

Public Sub PF2_RibbonPaste(ByVal control As Office.IRibbonControl)
    On Error GoTo Failed
    StartSession
    PF2_Paste
    Exit Sub
Failed:
    RibbonError "PF2_RibbonPaste", Err.Number, Err.Description, Err.Source
End Sub
Public Sub PF2_RibbonRefit(ByVal control As Office.IRibbonControl)
    On Error GoTo Failed
    StartSession
    PF2_RefitSheet
    Exit Sub
Failed:
    RibbonError "PF2_RibbonRefit", Err.Number, Err.Description, Err.Source
End Sub
Public Sub PF2_RibbonConvert(ByVal control As Office.IRibbonControl)
    On Error GoTo Failed
    StartSession
    PF2_ProcessSelection
    Exit Sub
Failed:
    RibbonError "PF2_RibbonConvert", Err.Number, Err.Description, Err.Source
End Sub
Public Sub PF2_RibbonAbout(ByVal control As Office.IRibbonControl)
    PF2_About
End Sub

Public Sub PF2_About()
    Dim status As String, stage As String
    stage = "About: CheckLocalization"
    On Error GoTo Failed
    CheckLocalization
    stage = "About: StartSession"
    StartSession
    stage = "About: status"
    If Not AutoEnabled Then
        status = ZH("968F 5355 5143 683C 81EA 52A8 7F29 653E FF1A 5173 95ED")
    ElseIf AutoStatus = 2 Then
        status = ZH("968F 5355 5143 683C 81EA 52A8 7F29 653E FF1A 5F53 524D 8868 56FE 7247 8D85 51FA 68C0 6D4B 4E0A 9650 FF0C 8BF7 624B 52A8 6821 6B63 3002")
    ElseIf AutoStatus = 3 Then
        status = ZH("968F 5355 5143 683C 81EA 52A8 7F29 653E FF1A 5B9A 65F6 68C0 6D4B 672A 542F 52A8 FF0C 8BF7 91CD 65B0 5207 6362 5F00 5173 3002")
    ElseIf AutoCache Is Nothing Then
        status = ZH("968F 5355 5143 683C 81EA 52A8 7F29 653E FF1A 5F53 524D 8868 672A 8DDF 8E2A 56FE 7247 3002")
    Else
        status = ZH("968F 5355 5143 683C 81EA 52A8 7F29 653E FF1A 5F53 524D 8DDF 8E2A 56FE 7247 6570 0020") & AutoCache.Count
    End If
    stage = "About: MsgBox"
    MsgBox ZH("0045 0078 0063 0065 006C 0020 56FE 7247 52A9 624B 0020") & PF2_Ping() & vbCrLf & status & vbCrLf & _
           ZH("0043 0074 0072 006C 002B 0056 0020 4FDD 6301 539F 751F 7C98 8D34 FF1B 901A 8FC7 56FE 7247 52A9 624B 5904 7406 56FE 7247 3002") & vbCrLf & _
           ZH("81EA 52A8 6216 624B 52A8 4FEE 6539 56FE 7247 53EF 80FD 6E05 7A7A 0020 0045 0078 0063 0065 006C 0020 64A4 9500 5386 53F2 3002 53EF 5173 95ED 968F 5355 5143 683C 81EA 52A8 7F29 653E 3002"), vbInformation
    Exit Sub
Failed:
    RibbonError stage, Err.Number, Err.Description, Err.Source
End Sub

Private Function CurrentSheet() As Worksheet
    On Error GoTo Done
    If TypeOf ActiveSheet Is Worksheet Then
        If Not ActiveWorkbook Is ThisWorkbook Then Set CurrentSheet = ActiveSheet
    End If
Done:
End Function

Private Function Editable(ByVal ws As Worksheet) As Boolean
    If ws Is Nothing Then
        MsgBox ZH("8BF7 5148 6253 5F00 666E 901A 5DE5 4F5C 8868 3002"), vbExclamation
    ElseIf ws.ProtectContents Or ws.ProtectDrawingObjects Then
        MsgBox ZH("5DE5 4F5C 8868 53D7 4FDD 62A4 FF0C 672A 8FDB 884C 4FEE 6539 3002"), vbExclamation
    Else
        Editable = True
    End If
End Function

Private Function CanFit(ByVal dest As Range) As Boolean
    CanFit = (dest.Width > 2 * PAD And dest.Height > 2 * PAD)
End Function

Private Function ClipboardHasPicture() As Boolean
    Dim png As Long, jfif As Long
    png = RegisterClipboardFormatW(StrPtr("PNG"))
    jfif = RegisterClipboardFormatW(StrPtr("JFIF"))
    ClipboardHasPicture = (IsClipboardFormatAvailable(2) <> 0 Or _
                           IsClipboardFormatAvailable(8) <> 0 Or _
                           IsClipboardFormatAvailable(17) <> 0 Or _
                           IsClipboardFormatAvailable(14) <> 0)
    If png <> 0 Then ClipboardHasPicture = ClipboardHasPicture Or (IsClipboardFormatAvailable(png) <> 0)
    If jfif <> 0 Then ClipboardHasPicture = ClipboardHasPicture Or (IsClipboardFormatAvailable(jfif) <> 0)
End Function

Private Function PictureOnly(ByVal s As Shape) As Boolean
    PictureOnly = (s.Type = msoPicture)
End Function

Private Function ShapeIDs(ByVal ws As Worksheet) As Object
    Dim d As Object, s As Shape
    Set d = CreateObject("Scripting.Dictionary")
    For Each s In ws.Shapes
        d(CStr(s.ID)) = True
    Next s
    Set ShapeIDs = d
End Function

Private Function OriginalRatio(ByVal s As Shape) As Double
    Dim p() As String, r As Double
    If Left$(s.Name, Len(PREFIX)) = PREFIX Then
        p = Split(s.Name, "_")
        If UBound(p) >= 2 Then r = Val(p(1))
    End If
    If r <= 0 And s.Height > 0 Then r = s.Width / s.Height
    OriginalRatio = r
End Function

Private Sub FitOne(ByVal s As Shape, ByVal dest As Range)
    Dim r As Double, w As Double, h As Double, newName As String
    Set dest = dest.Cells(1, 1).MergeArea
    If Not CanFit(dest) Then Err.Raise vbObjectError + 201, , ZH("76EE 6807 5355 5143 683C 5DF2 9690 85CF 6216 5C3A 5BF8 8FC7 5C0F 3002")
    r = OriginalRatio(s)
    If r <= 0 Then Err.Raise vbObjectError + 202, , ZH("56FE 7247 5BBD 9AD8 6BD4 4F8B 65E0 6548 3002")
    w = dest.Width - 2 * PAD
    h = dest.Height - 2 * PAD
    If w / h > r Then
        w = h * r
    Else
        h = w / r
    End If
    With s
        .LockAspectRatio = msoFalse
        .Width = w
        .Height = h
        .Left = dest.Left + (dest.Width - w) / 2
        .Top = dest.Top + (dest.Height - h) / 2
        .Placement = xlMoveAndSize
        .LockAspectRatio = msoTrue
        ' Save the original ratio in the shape name, not in its alt text.
        If Left$(.Name, Len(PREFIX)) <> PREFIX Then
            newName = PREFIX & Trim$(Str$(r)) & "_" & CStr(.ID)
            .Name = newName
        End If
    End With
End Sub

Private Function TryFit(ByVal s As Shape, ByVal dest As Range) As Boolean
    On Error GoTo Failed
    FitOne s, dest
    TryFit = True
Failed:
End Function

Private Function NewPicture(ByVal ws As Worksheet, ByVal old As Object, ByRef count As Long) As Shape
    Dim s As Shape
    count = 0
    For Each s In ws.Shapes
        If Not old.Exists(CStr(s.ID)) Then
            count = count + 1
            If PictureOnly(s) Then Set NewPicture = s
        End If
    Next s
    If count <> 1 Then Set NewPicture = Nothing
End Function

Public Sub PF2_Paste()
    Dim ws As Worksheet, dest As Range, old As Object, s As Shape
    Dim fmt As Variant, formats As Variant, newCount As Long, e As Long
    Dim lastError As String
    If Busy Then Exit Sub
    On Error GoTo Failed
    Set ws = CurrentSheet()
    If Not Editable(ws) Then Exit Sub
    If TypeName(Selection) <> "Range" Then
        MsgBox ZH("8BF7 5148 9009 4E2D 76EE 6807 5355 5143 683C 3002"), vbInformation
        Exit Sub
    End If
    Set dest = ActiveCell.MergeArea
    If Selection.Areas.Count <> 1 Then
        MsgBox ZH("8BF7 9009 4E2D 4E00 4E2A 5355 5143 683C 6216 4E00 4E2A 5408 5E76 5355 5143 683C 3002"), vbInformation
        Exit Sub
    End If
    If Selection.CountLarge <> 1 And Selection.Address <> dest.Address Then
        MsgBox ZH("8BF7 9009 4E2D 4E00 4E2A 5355 5143 683C 6216 4E00 4E2A 5408 5E76 5355 5143 683C 3002"), vbInformation
        Exit Sub
    End If
    If Not CanFit(dest) Then
        MsgBox ZH("8BF7 5148 589E 5927 76EE 6807 5355 5143 683C 7684 884C 9AD8 6216 5217 5BBD 3002"), vbInformation
        Exit Sub
    End If
    If Not ClipboardHasPicture() Then
        MsgBox ZH("526A 8D34 677F 6CA1 6709 53D7 652F 6301 7684 56FE 7247 3002 666E 901A 5185 5BB9 8BF7 4F7F 7528 0020 0043 0074 0072 006C 002B 0056 0020 7C98 8D34 3002"), vbInformation
        Exit Sub
    End If
    Busy = True
    Set old = ShapeIDs(ws)
    ' Explicit picture formats only. Never invoke the ordinary Paste command.
    ' Microsoft documents language-independent numeric formats: 0 PNG, 4 bitmap,
    ' 3 enhanced metafile, 1 JPEG. Stop if ANY object was created.
    formats = Array(0, 4, 3, 1)
    For Each fmt In formats
        Err.Clear
        On Error Resume Next
        ws.PasteSpecial Format:=fmt, Link:=False, DisplayAsIcon:=False
        e = Err.Number
        lastError = Err.Description
        On Error GoTo Failed
        Set s = NewPicture(ws, old, newCount)
        If newCount > 0 Then Exit For
        If e = 0 Then Exit For
    Next fmt
    If s Is Nothing Then
        If newCount > 0 Then
            MsgBox ZH("0045 0078 0063 0065 006C 0020 521B 5EFA 4E86 975E 9884 671F 5BF9 8C61 3002 672A 8FDB 4E00 6B65 4FEE 6539 FF0C 8BF7 68C0 67E5 5DE5 4F5C 8868 3002"), vbExclamation
        Else
            MsgBox ZH("672A 521B 5EFA 6D6E 52A8 56FE 7247 3002") & lastError, vbExclamation
        End If
        GoTo Finish
    End If
    If Not TryFit(s, dest) Then
        MsgBox ZH("56FE 7247 5DF2 7C98 8D34 FF0C 4F46 9002 914D 5931 8D25 FF0C 539F 56FE 7247 5DF2 4FDD 7559 3002"), vbExclamation
    End If
Finish:
    Busy = False
    PF2_TrackActive True
    Exit Sub
Failed:
    MsgBox ZH("56FE 7247 7C98 8D34 4E2D 6B62 FF1A") & Err.Description, vbExclamation
    Resume Finish
End Sub

Public Sub PF2_RefitSheet()
    FitPictures True
End Sub

Private Sub FitPictures(ByVal wholeSheet As Boolean)
    Dim ws As Worksheet, selected As Range, selectedShapes As ShapeRange
    Dim s As Shape, dest As Range, n As Long, skipped As Long, include As Boolean
    Dim singlePicture As Boolean, allPictures As Boolean, choice As VbMsgBoxResult
    If Busy Then Exit Sub
    On Error GoTo Failed
    Set ws = CurrentSheet()
    If Not Editable(ws) Then Exit Sub
    If wholeSheet Then
        If ws.Parent.ReadOnly Then
            MsgBox ZH("5F53 524D 5DE5 4F5C 7C3F 4E3A 53EA 8BFB FF0C 8BF7 5148 53E6 5B58 4E3A 53EF 7F16 8F91 526F 672C 3002"), vbInformation
            Exit Sub
        End If
        If ActiveWindow Is Nothing Then Exit Sub
        If ActiveWindow.SelectedSheets.Count <> 1 Then
            MsgBox ZH("8BF7 5148 53D6 6D88 5DE5 4F5C 8868 7EC4 5408 FF0C 518D 6267 884C 6279 91CF 56FE 7247 9002 914D 3002"), vbInformation
            Exit Sub
        End If
        If Application.CutCopyMode <> False Then
            MsgBox ZH("8BF7 5148 6309 0020 0045 0073 0063 0020 7ED3 675F 0020 0045 0078 0063 0065 006C 0020 7684 590D 5236 6216 526A 5207 72B6 6001 FF0C 518D 6267 884C 6279 91CF 56FE 7247 9002 914D 3002"), vbInformation
            Exit Sub
        End If
        choice = MsgBox(ZH("662F 5426 540C 65F6 9002 914D 5C1A 672A 5904 7406 7684 666E 901A 6D6E 52A8 56FE 7247 FF1F") & vbCrLf & _
                        ZH("662F FF1A 5904 7406 5168 8868 666E 901A 6D6E 52A8 56FE 7247 FF08 542B 0020 004C 006F 0067 006F 0020 7B49 FF09 3002") & vbCrLf & _
                        ZH("5426 FF1A 4EC5 6821 6B63 5DF2 7531 56FE 7247 52A9 624B 7BA1 7406 7684 56FE 7247 FF08 63A8 8350 FF09 3002") & vbCrLf & _
                        ZH("53D6 6D88 FF1A 4E0D 505A 4EFB 4F55 4FEE 6539 3002 8BF7 63D0 524D 5907 4EFD 3002"), _
                        vbYesNoCancel + vbQuestion + vbDefaultButton2)
        If choice = vbCancel Then Exit Sub
        allPictures = (choice = vbYes)
    Else
        If TypeName(Selection) = "Range" Then
            Set selected = Selection
        Else
            On Error Resume Next
            Set selectedShapes = Selection.ShapeRange
            On Error GoTo Failed
            If selectedShapes Is Nothing Then
                MsgBox ZH("8BF7 9009 62E9 6D6E 52A8 56FE 7247 6216 56FE 7247 5DE6 4E0A 89D2 6240 5728 7684 5355 5143 683C 3002"), vbInformation
                Exit Sub
            End If
        End If
        If Not selectedShapes Is Nothing Then
            If selectedShapes.Count = 1 Then singlePicture = PictureOnly(selectedShapes.Item(1))
        End If
        If Not singlePicture Then
            If MsgBox(ZH("662F 5426 9002 914D 9009 4E2D 7684 56FE 7247 FF1F 5982 9700 4FDD 7559 539F 72B6 FF0C 8BF7 5148 5907 4EFD 3002"), vbOKCancel + vbQuestion) <> vbOK Then Exit Sub
        End If
    End If
    Busy = True
    If Not selectedShapes Is Nothing Then
        For Each s In selectedShapes
            If PictureOnly(s) Then
                Set dest = s.TopLeftCell.MergeArea
                If TryFit(s, dest) Then n = n + 1 Else skipped = skipped + 1
            End If
        Next s
    Else
        For Each s In ws.Shapes
            If PictureOnly(s) Then
                ' Whole sheet: select only managed pictures by default.
                ' Never resize a rotated picture or a hidden/small cell in batch mode.
                include = False
                If wholeSheet Then
                    include = allPictures Or (Left$(s.Name, Len(PREFIX)) = PREFIX)
                Else
                    Set dest = s.TopLeftCell.MergeArea
                    include = Not (Application.Intersect(dest, selected) Is Nothing)
                End If
                If include Then
                    Set dest = s.TopLeftCell.MergeArea
                    If wholeSheet Then
                        If Abs(s.Rotation) > 0.01 Or Not AutoCellUsable(dest) Then
                            skipped = skipped + 1
                        ElseIf AutoEligible(s) Then
                            ' Only a managed, eligible picture can skip geometry writes.
                            If NeedsFit(s, dest) Or s.LockAspectRatio <> msoTrue Then
                                If TryFit(s, dest) Then n = n + 1 Else skipped = skipped + 1
                            Else
                                n = n + 1
                            End If
                        Else
                            If TryFit(s, dest) Then n = n + 1 Else skipped = skipped + 1
                        End If
                    Else
                        If TryFit(s, dest) Then n = n + 1 Else skipped = skipped + 1
                    End If
                End If
            End If
        Next s
    End If
    If wholeSheet Then
        MsgBox ZH("5DF2 9002 914D 6216 5DF2 7B26 5408 6BD4 4F8B FF1A") & n & vbCrLf & _
               ZH("8DF3 8FC7 6216 672A 80FD 9002 914D FF1A") & skipped, vbInformation
    ElseIf Not (singlePicture And n = 1 And skipped = 0) Then
        MsgBox ZH("5DF2 9002 914D 56FE 7247 FF1A") & n & vbCrLf & ZH("672A 9002 914D FF1A") & skipped, vbInformation
    End If
Finish:
    Busy = False
    PF2_TrackActive True
    Exit Sub
Failed:
    MsgBox ZH("56FE 7247 9002 914D 4E2D 6B62 FF1A") & Err.Description & vbCrLf & ZH("5DF2 5B8C 6210 FF1A") & n, vbExclamation
    Resume Finish
End Sub


' The unified button distinguishes Excel's cell and object selections.
' For mixed ranges, fit floating pictures first; use a separate cell-only
' selection for genuine in-cell pictures. No native paste is intercepted.
Public Sub PF2_ProcessSelection()
    Dim ws As Worksheet, selected As Range, s As Shape, dest As Range
    If Busy Then Exit Sub
    On Error GoTo Failed
    Set ws = CurrentSheet()
    If Not Editable(ws) Then Exit Sub
    If TypeName(Selection) <> "Range" Then
        FitPictures False
        Exit Sub
    End If
    Set selected = Selection
    If selected.CountLarge > MAX_CONVERT Then
        MsgBox ZH("6BCF 6B21 6700 591A 9009 62E9 0020 0031 0030 0030 0030 0020 4E2A 5355 5143 683C 3002"), vbInformation
        Exit Sub
    End If
    For Each s In ws.Shapes
        If PictureOnly(s) Then
            Set dest = s.TopLeftCell.MergeArea
            If Not (Application.Intersect(dest, selected) Is Nothing) Then
                FitPictures False
                Exit Sub
            End If
        End If
    Next s
    PF2_Convert
    Exit Sub
Failed:
    MsgBox ZH("56FE 7247 5904 7406 4E2D 6B62 FF1A") & Err.Description, vbExclamation
End Sub

Public Sub PF2_Convert()
    Dim ws As Worksheet, selected As Range, c As Range, dest As Range
    Dim old As Object, s As Shape, newCount As Long, e As Long
    Dim n As Long, skipped As Long, fitErrors As Long, reason As String
    If Busy Then Exit Sub
    On Error GoTo Failed
    Set ws = CurrentSheet()
    If Not Editable(ws) Then Exit Sub
    If TypeName(Selection) <> "Range" Then
        MsgBox ZH("8BF7 9009 62E9 5305 542B 5185 5D4C 56FE 7247 7684 5355 5143 683C 3002"), vbInformation
        Exit Sub
    End If
    Set selected = Selection
    If selected.CountLarge > MAX_CONVERT Then
        MsgBox ZH("6BCF 6B21 6700 591A 9009 62E9 0020 0031 0030 0030 0030 0020 4E2A 5355 5143 683C 3002"), vbInformation
        Exit Sub
    End If
    If MsgBox(ZH("662F 5426 5C06 6240 9009 5355 5143 683C 5185 5D4C 56FE 7247 8F6C 6362 4E3A 517C 5BB9 6D6E 52A8 56FE 7247 FF1F") & vbCrLf & _
              ZH("6B64 64CD 4F5C 6539 53D8 56FE 7247 5B58 50A8 65B9 5F0F FF0C 516C 5F0F 5355 5143 683C 5C06 8DF3 8FC7 3002") & vbCrLf & _
              ZH("8BF7 5148 5907 4EFD 3002"), vbOKCancel + vbQuestion) <> vbOK Then Exit Sub
    Busy = True
    For Each c In selected.Cells
        Set dest = c.MergeArea
        If c.Address = dest.Cells(1, 1).Address And Not c.HasFormula And CanFit(dest) Then
            Set old = ShapeIDs(ws)
            Err.Clear
            On Error Resume Next
            ' Late binding avoids compile-time dependence on modern Excel API.
            CallByName c, "PlacePictureOverCells", VbMethod
            e = Err.Number
            reason = Err.Description
            On Error GoTo Failed
            If e = 438 Or e = 445 Then
                MsgBox ZH("5F53 524D 0020 0045 0078 0063 0065 006C 0020 7248 672C 4E0D 652F 6301 5185 5D4C 56FE 7247 8F6C 6362 63A5 53E3 3002") & vbCrLf & _
                       ZH("666E 901A 6D6E 52A8 56FE 7247 9002 914D 4ECD 53EF 4F7F 7528 3002"), vbInformation
                GoTo Finish
            End If
            Set s = NewPicture(ws, old, newCount)
            If newCount > 0 Then
                If s Is Nothing Then
                    MsgBox ZH("521B 5EFA 4E86 975E 9884 671F 5BF9 8C61 FF0C 5DF2 505C 6B62 8F6C 6362 FF0C 8BF7 68C0 67E5 5DE5 4F5C 8868 3002"), vbExclamation
                    GoTo Report
                End If
                n = n + 1
                If Not TryFit(s, dest) Then fitErrors = fitErrors + 1
            ElseIf e <> 0 Then
                skipped = skipped + 1
            End If
        End If
    Next c
Report:
    MsgBox ZH("5DF2 8F6C 6362 FF1A") & n & vbCrLf & ZH("9002 914D 5931 8D25 FF1A") & fitErrors & vbCrLf & _
           ZH("5355 5143 683C 62A5 9519 FF1A") & skipped, vbInformation
Finish:
    Busy = False
    PF2_TrackActive True
    Exit Sub
Failed:
    MsgBox ZH("56FE 7247 8F6C 6362 4E2D 6B62 FF1A") & Err.Description & vbCrLf & ZH("5DF2 8F6C 6362 FF1A") & n, vbExclamation
    Resume Finish
End Sub


' --- Auto correction: active worksheet only; no cell writes, no clipboard writes. ---
' The cache records the actual current anchor, cell width/height and shape ID.
' It is rebuilt only on activation or an explicit picture command. Existing
' entries are retained on same-sheet refresh so pending resize changes are not lost.
' Never use guessed destinations if a row/column is hidden or too small.
Private Function AutoEligible(ByVal s As Shape) As Boolean
    Dim p() As String
    On Error GoTo Done
    If Not PictureOnly(s) Then Exit Function
    If Left$(s.Name, Len(PREFIX)) <> PREFIX Then Exit Function
    If s.Placement <> xlMoveAndSize Then Exit Function
    If Abs(s.Rotation) > 0.01 Then Exit Function
    p = Split(s.Name, "_")
    If UBound(p) < 2 Then Exit Function
    If Val(p(1)) <= 0 Then Exit Function
    AutoEligible = True
Done:
End Function

Private Function AutoCellUsable(ByVal dest As Range) As Boolean
    Dim h As Variant, w As Variant
    On Error GoTo Done
    h = dest.EntireRow.Hidden
    w = dest.EntireColumn.Hidden
    If IsNull(h) Or IsNull(w) Then Exit Function
    If CBool(h) Or CBool(w) Then Exit Function
    AutoCellUsable = CanFit(dest)
Done:
End Function

Private Function Snapshot(ByVal s As Shape, ByVal dest As Range) As Variant
    Snapshot = Array(dest.Address, CDbl(dest.Width), CDbl(dest.Height), CLng(s.ID))
End Function

Private Sub CancelTick()
    If Not TimerPending Then Exit Sub
    On Error Resume Next
    Err.Clear
    Application.OnTime EarliestTime:=TimerAt, Procedure:=Qualified("PF2_AutoTick"), Schedule:=False
    ' If Excel rejects cancellation, retain the pending flag so we cannot
    ' schedule a duplicate. The eventual callback checks AutoEnabled again.
    If Err.Number = 0 Then TimerPending = False
    On Error GoTo 0
End Sub

Private Sub StopTracking()
    CancelTick
    Set AutoCache = Nothing
    Set AutoSheet = Nothing
    AutoStatus = 0
End Sub

Private Sub ScheduleTick()
    If TimerPending Or Not AutoEnabled Then Exit Sub
    If AutoSheet Is Nothing Or AutoCache Is Nothing Then Exit Sub
    If AutoCache.Count = 0 Then Exit Sub
    On Error GoTo Failed
    TimerAt = DateAdd("s", AUTO_INTERVAL, Now)
    Application.OnTime EarliestTime:=TimerAt, Procedure:=Qualified("PF2_AutoTick")
    TimerPending = True
    AutoStatus = 1
    Exit Sub
Failed:
    TimerPending = False
    AutoStatus = 3
End Sub

Public Sub PF2_TrackActive(Optional ByVal refresh As Boolean = False)
    Dim ws As Worksheet, s As Shape, dest As Range
    Dim nextCache As Object, info As Variant, sameSheet As Boolean, keep As Boolean
    If Busy Or Not AutoEnabled Then Exit Sub
    On Error GoTo Failed
    If Not Application.Visible Then
        StopTracking
        Exit Sub
    End If
    Set ws = CurrentSheet()
    If ws Is Nothing Then
        StopTracking
        Exit Sub
    End If
    If ws.Parent.ReadOnly Or ws.ProtectContents Or ws.ProtectDrawingObjects Then
        StopTracking
        Exit Sub
    End If
    If Not AutoSheet Is Nothing Then sameSheet = (AutoSheet Is ws)
    If sameSheet And Not refresh Then Exit Sub
    If Not sameSheet Then StopTracking
    Set AutoSheet = ws
    AutoStatus = 0
    If ws.Shapes.Count > AUTO_MAX_SHAPES Then GoTo OverLimit
    Set nextCache = CreateObject("Scripting.Dictionary")
    For Each s In ws.Shapes
        If AutoEligible(s) Then
            Set dest = s.TopLeftCell.MergeArea
            keep = False
            If sameSheet And Not AutoCache Is Nothing Then
                If AutoCache.Exists(s.Name) Then
                    info = AutoCache(s.Name)
                    keep = (CLng(info(3)) = s.ID)
                End If
            End If
            If Not keep Then info = Snapshot(s, dest)
            nextCache.Add s.Name, info
            If nextCache.Count > AUTO_MAX_PICTURES Then GoTo OverLimit
        End If
    Next s
    Set AutoCache = nextCache
    If AutoCache.Count > 0 Then
        AutoStatus = 1
        ScheduleTick
    Else
        CancelTick
    End If
    Exit Sub
OverLimit:
    CancelTick
    Set AutoCache = Nothing
    AutoStatus = 2
    Exit Sub
Failed:
    StopTracking
End Sub

' No cell-change handler. A paste that changes row/column size can still
' qualify as a real geometry change; VBA shape writes can clear undo.
' Only a measured width/height change of the SAME anchor permits refitting.
Private Function NeedsFit(ByVal s As Shape, ByVal dest As Range) As Boolean
    Dim r As Double, w As Double, h As Double, x As Double, y As Double
    r = OriginalRatio(s)
    If r <= 0 Then Exit Function
    w = dest.Width - 2 * PAD
    h = dest.Height - 2 * PAD
    If w <= 0 Or h <= 0 Then Exit Function
    If w / h > r Then
        w = h * r
    Else
        h = w / r
    End If
    x = dest.Left + (dest.Width - w) / 2
    y = dest.Top + (dest.Height - h) / 2
    NeedsFit = (Abs(s.Width - w) > GEOM_EPS Or Abs(s.Height - h) > GEOM_EPS Or _
                Abs(s.Left - x) > GEOM_EPS Or Abs(s.Top - y) > GEOM_EPS)
End Function

Private Sub CheckOne(ByVal ws As Worksheet, ByVal key As String)
    Dim s As Shape, dest As Range, previous As Range, info As Variant
    Dim changed As Boolean
    On Error GoTo Failed
    Set s = ws.Shapes.Item(key)
    If Not AutoEligible(s) Then GoTo Failed
    Set dest = s.TopLeftCell.MergeArea
    info = AutoCache(key)
    If CLng(info(3)) <> s.ID Then
        AutoCache(key) = Snapshot(s, dest)
        Exit Sub
    End If
    Set previous = ws.Range(CStr(info(0)))
    If Not AutoCellUsable(previous) Then
        ' Mark as pending without re-anchoring to a neighboring visible cell.
        info(1) = -1#
        info(2) = -1#
        AutoCache(key) = info
        Exit Sub
    End If
    If dest.Address <> CStr(info(0)) Then
        ' A moved picture or inserted/deleted row may change its anchor.
        ' Accept the new native anchor; never move a picture back to a stale address.
        If AutoCellUsable(dest) Then AutoCache(key) = Snapshot(s, dest)
        Exit Sub
    End If
    If Not AutoCellUsable(dest) Then Exit Sub
    changed = (Abs(CDbl(info(1)) - dest.Width) > DIM_EPS Or _
               Abs(CDbl(info(2)) - dest.Height) > DIM_EPS)
    If Not changed Then Exit Sub
    If NeedsFit(s, dest) Then
        If Not TryFit(s, dest) Then GoTo Failed
    End If
    AutoCache(key) = Snapshot(s, dest)
    Exit Sub
Failed:
    ' Stop retrying this object; a manual command or sheet activation re-tracks it.
    On Error Resume Next
    If Not AutoCache Is Nothing Then
        If AutoCache.Exists(key) Then AutoCache.Remove key
    End If
    On Error GoTo 0
End Sub

Private Sub CheckTracked()
    Dim ws As Worksheet, key As Variant, keys As Variant
    If Busy Or Not AutoEnabled Then Exit Sub
    If AutoSheet Is Nothing Or AutoCache Is Nothing Then Exit Sub
    If AutoCache.Count = 0 Then Exit Sub
    On Error GoTo Done
    If Not Application.Visible Or Not Application.Ready Then Exit Sub
    If Application.CalculationState = xlCalculating Then Exit Sub
    If Application.CutCopyMode <> False Then Exit Sub
    Set ws = CurrentSheet()
    If ws Is Nothing Then Exit Sub
    If Not (AutoSheet Is ws) Then Exit Sub
    If ws.Parent.ReadOnly Or ws.ProtectContents Or ws.ProtectDrawingObjects Then Exit Sub
    If ActiveWindow Is Nothing Then Exit Sub
    If ActiveWindow.SelectedSheets.Count <> 1 Then Exit Sub
    If ws.Shapes.Count > AUTO_MAX_SHAPES Then
        CancelTick
        Set AutoCache = Nothing
        AutoStatus = 2
        Exit Sub
    End If
    Busy = True
    keys = AutoCache.Keys
    For Each key In keys
        CheckOne ws, CStr(key)
    Next key
Done:
    Busy = False
End Sub

Public Sub PF2_AutoTick()
    ' Only one outstanding appointment; do not queue overlapping checks.
    If Not TimerPending Then Exit Sub
    TimerPending = False
    If Not AutoEnabled Then Exit Sub
    On Error GoTo Done
    PF2_TrackActive False
    CheckTracked
Done:
    ScheduleTick
End Sub

Public Sub PF2_AutoBeforeSave(ByVal wb As Workbook)
    On Error GoTo Done
    If Not AutoEnabled Or Busy Then Exit Sub
    If AutoSheet Is Nothing Then Exit Sub
    If AutoSheet.Parent Is wb Then CheckTracked
Done:
End Sub

Public Sub PF2_AutoBeforeClose(ByVal wb As Workbook)
    ' Do not stop for a normal workbook close that the user might cancel.
    ' Sheet/window activation or the next timer rebinds the active sheet.
    If wb Is ThisWorkbook Then EndSession
End Sub

' UTF-16 code units expressed as ASCII keep module import locale-independent.
' Decode digits explicitly: do not pass a VBA literal suffix to CLng(string).
Public Function ZH(ByVal hexUnits As String) As String
    Const HEX_DIGITS As String = "0123456789ABCDEF"
    Dim part As Variant, token As String, result As String
    Dim codeUnit As Long, digit As Long, i As Long
    For Each part In Split(hexUnits, " ")
        token = CStr(part)
        If Len(token) > 0 Then
            If Len(token) <> 4 Then Err.Raise vbObjectError + 230, "ZH", "Invalid UTF-16 token: " & token
            codeUnit = 0
            For i = 1 To 4
                digit = InStr(1, HEX_DIGITS, Mid$(token, i, 1), vbBinaryCompare) - 1
                If digit < 0 Then Err.Raise vbObjectError + 231, "ZH", "Invalid hex digit: " & token
                codeUnit = codeUnit * 16 + digit
            Next i
            ' Signed representation is within ChrW's documented Windows range.
            If codeUnit > 32767 Then codeUnit = codeUnit - 65536
            result = result & ChrW(codeUnit)
        End If
    Next part
    ZH = result
End Function

Private Sub RibbonError(ByVal stage As String, ByVal number As Long, ByVal description As String, ByVal source As String)
    ' Do not use ZH here: localization errors must not hide their own diagnostics.
    MsgBox "PictureFit " & PF2_Ping() & vbCrLf & "Stage: " & stage & vbCrLf & _
           "Error: " & CStr(number) & vbCrLf & "Source: " & source & vbCrLf & description, vbExclamation
End Sub

Private Sub CheckLocalization()
    ' Exercise ASCII, CJK, signed-high UTF-16, punctuation and an empty input.
    Dim sample As String
    sample = ZH("0041 4E2D 81EA FF1A 0020 0036")
    If Len(sample) <> 6 Then Err.Raise vbObjectError + 232, "CheckLocalization", "Wrong decoded length"
    If AscW(Mid$(sample, 1, 1)) <> 65 Or AscW(Mid$(sample, 2, 1)) <> 20013 Then _
        Err.Raise vbObjectError + 233, "CheckLocalization", "Wrong ASCII/CJK decode"
    If AscW(Mid$(sample, 3, 1)) <> -32278 Or AscW(Mid$(sample, 4, 1)) <> -230 Then _
        Err.Raise vbObjectError + 234, "CheckLocalization", "Wrong high UTF-16 decode"
    If Right$(sample, 2) <> " 6" Or Len(ZH("")) <> 0 Then _
        Err.Raise vbObjectError + 235, "CheckLocalization", "Wrong whitespace/empty decode"
End Sub
