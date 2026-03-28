Attribute VB_Name = "Core"
Option Explicit

Public Declare PtrSafe Function SetTimer Lib "user32" (ByVal handler As LongPtr, ByVal id As LongPtr, ByVal time As Long, ByVal pointer As LongPtr) As LongPtr
Public Declare PtrSafe Function KillTimer Lib "user32" (ByVal handler As LongPtr, ByVal id As LongPtr) As Long

Public TimeLimit As Double
Public StartTime As Double
Public SlideStart As Long
Public SlideEnd As Long
Public IsSlideStartAuto As Boolean
Public IsSlideEndAuto As Boolean

Private TimerID As LongPtr
Private Process() As Double
Private IsWeighted As Boolean

Public Sub Setup()

    Dim designer As Master, x As Design
    Dim targets As Variant, target As Variant: targets = Array("Background", "Bar", "Marker")

    Dim width As Single: width = ActivePresentation.PageSetup.SlideWidth
    Dim height As Single: height = ActivePresentation.PageSetup.SlideHeight

    For Each x In ActivePresentation.Designs

        Set designer = x.SlideMaster

        Reset designer

        Build designer, "Background", 0, height - DefaultBarSize, width, DefaultBarSize, RGB(191, 191, 191)
        Build designer, "Bar", 0, height - DefaultBarSize, 0, DefaultBarSize, RGB(255, 0, 0)
        Build designer, "Marker", 0, height - DefaultBarSize, DefaultBarSize, DefaultBarSize, RGB(0, 0, 255)

    Next x

    MsgBox "PaceMaker Set."

End Sub

Public Sub Adjust()

    TimeLimit = IIf(TimeLimit <= 0, DefaultTimeLimit, TimeLimit)

    SlideStart = IIf(SlideStart <= 0, 1, SlideStart)

    Dim last As Long: last = IIf(IsSlideEndAuto Or SlideEnd <= 0, ActivePresentation.Slides.Count, SlideEnd)

    Dim weight As Double, i As Long, weights As Double: weights = 0

    For i = SlideStart To last

        weight = ActivePresentation.Slides(i).SlideShowTransition.AdvanceTime
        weights = weights + IIf(weight <= 0, DefaultTimePage, weight)

    Next i

    If weights <= 0 Then

        Exit Sub

    End If

    For i = SlideStart To last

        With ActivePresentation.Slides(i).SlideShowTransition

            weight = IIf(.AdvanceTime <= 0, DefaultTimePage, .AdvanceTime)
            .AdvanceTime = Round((weight / weights) * TimeLimit, 0)

        End With

    Next i

    MsgBox "Time adjusted."

End Sub

Public Sub Delete()

    StopRealTimeUpdate
    StartTime = 0

    Dim designer As Master, x As Design
    Dim targets As Variant, target As Variant: targets = Array("Background", "Bar", "Marker")

    For Each x In ActivePresentation.Designs

        On Error Resume Next

        Set designer = x.SlideMaster

        Reset designer

        On Error GoTo 0

    Next x

End Sub

Public Sub StartRealTimeUpdate()

    If TimerID = 0 Then

        TimerID = SetTimer(0, 0, DefaultTimeUpdate, AddressOf BarUpdate)

    End If

End Sub

Public Sub StopRealTimeUpdate()

    If TimerID <> 0 Then

        KillTimer 0, TimerID
        TimerID = 0

    End If

End Sub

Public Sub BarUpdate(ByVal handler As LongPtr, ByVal id As LongPtr, ByVal time As Long, ByVal pointer As LongPtr)

    If StartTime = 0 Or SlideShowWindows.Count = 0 Then

        StopRealTimeUpdate

        Exit Sub

    End If

    Dim designer As Master, x As Design
    Dim progress As Double: progress = (Timer - StartTime) / (IIf(TimeLimit <= 0, DefaultTimeLimit, TimeLimit)): If progress > 1 Then progress = 1

    For Each x In ActivePresentation.Designs

        On Error Resume Next

        Set designer = x.SlideMaster

        designer.Shapes("Bar").width = ActivePresentation.PageSetup.SlideWidth * progress

        On Error GoTo 0

    Next x

End Sub

Public Sub OnSlideShowPageChange(ByVal window As SlideShowWindow)

    Dim total As Long: total = ActivePresentation.Slides.Count

    SlideStart = IIf(IsSlideStartAuto Or SlideStart <= 0, 1, SlideStart)
    SlideEnd = IIf(IsSlideEndAuto Or SlideEnd <= 0, total, SlideEnd)

    Dim here As Long, i As Long: here = window.View.CurrentShowPosition

    If here >= SlideStart And StartTime = 0 Then

        ActivePresentation.SlideShowSettings.AdvanceMode = ppSlideShowManualAdvance

        ReDim Process(1 To total): IsWeighted = False

        Dim weights As Double, weight As Double

        For i = SlideStart To SlideEnd

            weight = ActivePresentation.Slides(i).SlideShowTransition.AdvanceTime

            IsWeighted = IsWeighted Or (weight > 0)

            weights = weights + IIf(weight <= 0, DefaultTimePage, weight)

        Next i

        Dim division As Double: division = IIf(weights <= 0, 1, weights): weights = 0

        For i = SlideStart To SlideEnd

            weight = ActivePresentation.Slides(i).SlideShowTransition.AdvanceTime

            weights = weights + IIf(weight <= 0, DefaultTimePage, weight)

            Process(i) = weights / division

        Next i

        StartTime = Timer: StartRealTimeUpdate

    End If

    Dim progress As Double, n As Long: n = SlideEnd - SlideStart + 1

    Select Case True

        Case here < SlideStart: progress = 0
        Case here > SlideEnd:   progress = 1
        Case Else:              progress = IIf(IsWeighted, Process(here), (here - SlideStart + 1) / IIf(n <= 0, 1, n))

    End Select

    Dim designer As Master, x As Design
    Dim width As Single: width = ActivePresentation.PageSetup.SlideWidth

    For Each x In ActivePresentation.Designs

        On Error Resume Next

        Set designer = x.SlideMaster

        Dim marker As Shape: Set marker = designer.Shapes("Marker")

        If Not marker Is Nothing Then

            With marker

                Select Case True

                    Case (width * progress) < (.width / 2):         .Left = 0
                    Case (width * progress) > width - (.width / 2): .Left = width - .width
                    Case Else:                                      .Left = (width * progress) - (.width / 2)

                End Select

            End With

        End If

        On Error GoTo 0

    Next x

End Sub

Public Sub OnSlideShowTerminate(ByVal window As SlideShowWindow)

    StopRealTimeUpdate
    StartTime = 0

End Sub

Private Sub Reset(designer As Master)

    Dim targets As Variant, target As Variant: targets = Array("Background", "Bar", "Marker")

    For Each target In targets

        On Error Resume Next

        designer.Shapes(target).Delete

        On Error GoTo 0

    Next target

End Sub

Private Sub Build(target As Master, name As String, x As Single, y As Single, w As Single, h As Single, colour As Long)

    With target.Shapes.AddShape(msoShapeRectangle, x, y, w, h)

        .name = name
        .Fill.ForeColor.RGB = colour
        .Line.Visible = msoFalse

    End With

End Sub