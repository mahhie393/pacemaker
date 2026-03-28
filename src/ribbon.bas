Attribute VB_Name = "Ribbon"
Option Explicit

Public UI As IRibbonUI

Private handler As New Monitor

Private Function S2HMS(ByVal time As Double) As String

    Dim h As Long: h = Int(time / 3600)
    Dim m As Long: m = Int((time Mod 3600) / 60)
    Dim s As Long: s = Int(time Mod 60)

    S2HMS = Format(h, "00") & ":" & Format(m, "00") & ":" & Format(s, "00")

End Function

Private Function HMS2S(ByVal text As String) As Double

    Dim parts() As String: parts = Split(text, ":")

    Dim s As Double

    On Error Resume Next

    If UBound(parts) = 0 Then

        s = CDbl(parts(0))

    ElseIf UBound(parts) = 1 Then

        s = CDbl(parts(0)) * 60 + CDbl(parts(1))

    ElseIf UBound(parts) >= 2 Then

        s = CDbl(parts(0)) * 3600 + CDbl(parts(1)) * 60 + CDbl(parts(2))

    End If

    On Error GoTo 0

    HMS2S = s

End Function

Public Sub OnLoad(ribbon As IRibbonUI)

    Set UI = ribbon
    Set handler.Process = Application

    If TimeLimit = 0 Then

        TimeLimit = DefaultTimeLimit

    End If

    IsSlideStartAuto = True
    IsSlideEndAuto = True

End Sub

Public Sub GetSlideStart(controller As IRibbonControl, ByRef answer)

    answer = IIf(IsSlideStartAuto, "Auto (First)", CStr(SlideStart))

End Sub

Public Sub GetSlideEnd(controller As IRibbonControl, ByRef answer)

    answer = IIf(IsSlideEndAuto, "Auto (Last)", CStr(SlideEnd))

End Sub

Public Sub GetTimeTotal(controller As IRibbonControl, ByRef answer)

    answer = S2HMS(IIf(TimeLimit = 0, DefaultTimeLimit, TimeLimit))

End Sub

Public Sub GetTimeSlide(controller As IRibbonControl, ByRef answer)

    Dim time As Double

    On Error Resume Next

    If ActiveWindow.Selection.Type = ppSelectionSlides Then

        time = ActiveWindow.Selection.SlideRange(1).SlideShowTransition.AdvanceTime

    Else

        time = ActiveWindow.View.Slide.SlideShowTransition.AdvanceTime

    End If

    On Error GoTo 0

    answer = S2HMS(IIf(time <= 0, DefaultTimePage, time))

End Sub

Public Sub OnChangeSlideStart(controller As IRibbonControl, text As String)

    If text = "Auto (First)" Or text = "Auto" Or text = "" Then

        IsSlideStartAuto = True

    ElseIf IsNumeric(text) Then

        IsSlideStartAuto = False
        SlideStart = CLng(text)

    End If

    If Not UI Is Nothing Then

        UI.InvalidateControl "cbSlideStart"

    End If

End Sub

Public Sub OnChangeSlideEnd(controller As IRibbonControl, text As String)

    If text = "Auto (Last)" Or text = "Auto" Or text = "" Then

        IsSlideEndAuto = True

    ElseIf IsNumeric(text) Then

        IsSlideEndAuto = False
        SlideEnd = CLng(text)

    End If

    If Not UI Is Nothing Then

        UI.InvalidateControl "cbSlideEnd"

    End If

End Sub

Public Sub OnChangeTimeTotal(controller As IRibbonControl, text As String)

    Dim time As Double

    On Error Resume Next

    time = HMS2S(text)

    If text = "" Or Err.Number <> 0 Or time <= 0 Then

        TimeLimit = DefaultTimeLimit

        Err.Clear

    Else

        TimeLimit = time

    End If

    On Error GoTo 0

    If Not UI Is Nothing Then

        UI.InvalidateControl "ebTimeTotal"

    End If

End Sub

Public Sub OnChangeTimeSlide(controller As IRibbonControl, text As String)

    Dim time As Double

    If text = "" Or text = "0" Or text = "00:00:00" Then

        time = 0

    Else

        On Error Resume Next

        time = HMS2S(text)

        If Err.Number <> 0 Then

            time = DefaultTimePage

            Err.Clear

        End If

        On Error GoTo 0

    End If

    On Error Resume Next

    Dim current As Slide: Set current = ActiveWindow.View.Slide

    If Not current Is Nothing Then

        current.SlideShowTransition.AdvanceTime = time

    End If

    If Not UI Is Nothing Then

        UI.InvalidateControl "ebTimeSlide"

    End If

    On Error GoTo 0

End Sub

Public Sub OnActionSetup(controller As IRibbonControl)

    Call Setup

End Sub

Public Sub OnActionAdjust(controller As IRibbonControl)

    Call Adjust

    On Error Resume Next

    If Not UI Is Nothing Then

        UI.InvalidateControl "ebTimeSlide"

    End If

    On Error GoTo 0

End Sub

Public Sub OnActionDelete(controller As IRibbonControl)

    Call Delete

End Sub