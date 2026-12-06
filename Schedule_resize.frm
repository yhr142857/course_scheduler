VERSION 5.00
Begin VB.Form Schedule_resize
   Caption         =   "日程设置"
   ClientHeight    =   9540
   ClientLeft      =   9480
   ClientTop       =   5595
   ClientWidth     =   8160
   LinkTopic       =   "Form1"
   ScaleHeight     =   9540
   ScaleWidth      =   8160
   StartUpPosition =   3  '窗口缺省
   Begin VB.CommandButton Command2
      Caption         =   "取消"
      Height          =   555
      Left            =   4500
      TabIndex        =   16
      Top             =   8700
      Width           =   1335
   End
   Begin VB.CommandButton Command1
      Caption         =   "确定"
      Height          =   555
      Left            =   2460
      TabIndex        =   15
      Top             =   8700
      Width           =   1335
   End
   Begin VB.TextBox TextGlobalForbidden
      BeginProperty Font
         Name            =   "新宋体"
         Size            =   10.5
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   360
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   14
      Top             =   7380
      Width           =   7440
   End
   Begin VB.CommandButton Command3
      Caption         =   "填充到启用日期"
      Height          =   495
      Left            =   4320
      TabIndex        =   2
      Top             =   540
      Width           =   1935
   End
   Begin VB.TextBox TextDefault
      Height          =   495
      Left            =   2700
      TabIndex        =   1
      Top             =   540
      Width           =   1215
   End
   Begin VB.TextBox TextSunday
      Height          =   375
      Left            =   6000
      TabIndex        =   13
      Top             =   5940
      Width           =   1215
   End
   Begin VB.CheckBox CheckSunday
      Caption         =   "星期天上课"
      Height          =   375
      Left            =   360
      TabIndex        =   12
      Top             =   5940
      Width           =   1935
   End
   Begin VB.TextBox TextSaturday
      Height          =   375
      Left            =   6000
      TabIndex        =   11
      Top             =   5280
      Width           =   1215
   End
   Begin VB.CheckBox CheckSaturday
      Caption         =   "星期六上课"
      Height          =   375
      Left            =   360
      TabIndex        =   10
      Top             =   5280
      Width           =   1935
   End
   Begin VB.TextBox TextFriday
      Height          =   375
      Left            =   6000
      TabIndex        =   9
      Top             =   4620
      Width           =   1215
   End
   Begin VB.TextBox TextThursday
      Height          =   375
      Left            =   6000
      TabIndex        =   8
      Top             =   3960
      Width           =   1215
   End
   Begin VB.TextBox TextWednesday
      Height          =   375
      Left            =   6000
      TabIndex        =   7
      Top             =   3300
      Width           =   1215
   End
   Begin VB.TextBox TextTuesday
      Height          =   375
      Left            =   6000
      TabIndex        =   6
      Top             =   2640
      Width           =   1215
   End
   Begin VB.TextBox TextMonday
      Height          =   375
      Left            =   6000
      TabIndex        =   5
      Top             =   1980
      Width           =   1215
   End
   Begin VB.Label LabelGlobalForbidden
      Caption         =   "全局禁排时段（对所有课程生效，格式：周三-4,周五-6；可留空）："
      Height          =   435
      Left            =   360
      TabIndex        =   17
      Top             =   6900
      Width           =   7440
   End
   Begin VB.Label LabelDayCount
      Caption         =   "每天课节数（填写 1 到 20；周末未勾选上课时不参与排课）："
      Height          =   375
      Left            =   360
      TabIndex        =   4
      Top             =   1440
      Width           =   6960
   End
   Begin VB.Label LabelSunday
      Caption         =   "星期天课节数："
      Height          =   375
      Left            =   3000
      TabIndex        =   25
      Top             =   5940
      Width           =   2175
   End
   Begin VB.Label LabelSaturday
      Caption         =   "星期六课节数："
      Height          =   375
      Left            =   3000
      TabIndex        =   24
      Top             =   5280
      Width           =   2175
   End
   Begin VB.Label LabelFriday
      Caption         =   "星期五课节数："
      Height          =   375
      Left            =   3000
      TabIndex        =   23
      Top             =   4620
      Width           =   2175
   End
   Begin VB.Label LabelThursday
      Caption         =   "星期四课节数："
      Height          =   375
      Left            =   3000
      TabIndex        =   22
      Top             =   3960
      Width           =   2175
   End
   Begin VB.Label LabelWednesday
      Caption         =   "星期三课节数："
      Height          =   375
      Left            =   3000
      TabIndex        =   21
      Top             =   3300
      Width           =   2175
   End
   Begin VB.Label LabelTuesday
      Caption         =   "星期二课节数："
      Height          =   375
      Left            =   3000
      TabIndex        =   20
      Top             =   2640
      Width           =   2175
   End
   Begin VB.Label LabelMonday
      Caption         =   "星期一课节数："
      Height          =   375
      Left            =   3000
      TabIndex        =   19
      Top             =   1980
      Width           =   2175
   End
   Begin VB.Label LabelDefault
      Caption         =   "快捷填充课节数："
      Height          =   375
      Left            =   360
      TabIndex        =   0
      Top             =   600
      Width           =   2055
   End
End
Attribute VB_Name = "Schedule_resize"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Function ReadRequiredDayCount(ByVal valueText As String, ByVal dayName As String, ByRef dayCount As Integer) As Boolean
    If Not TryParsePositiveInteger(valueText, dayCount) Or dayCount > MAX_PER_DAY Then
        MsgBox dayName & "的课节数应为 1 到 " & CStr(MAX_PER_DAY) & " 的整数。", vbExclamation, "日程设置"
        Exit Function
    End If
    ReadRequiredDayCount = True
End Function

Private Function ReadWeekendDayCount(ByVal isEnabled As Boolean, ByVal valueText As String, ByVal dayName As String, ByRef dayCount As Integer) As Boolean
    If Not isEnabled Then
        dayCount = 0
        ReadWeekendDayCount = True
        Exit Function
    End If
    ReadWeekendDayCount = ReadRequiredDayCount(valueText, dayName, dayCount)
End Function

Private Sub Command1_Click()
    Dim candidateDays(0 To DAYS_PER_WEEK - 1) As Integer
    Dim oldDays(0 To DAYS_PER_WEEK - 1) As Integer
    Dim oldForbidden(0 To MAX_SLOTS - 1) As Integer
    Dim candidateMaximum As Integer
    Dim oldMaximum As Integer
    Dim oldSaturday As Boolean
    Dim oldSunday As Boolean
    Dim dayIndex As Integer
    Dim slotIndex As Integer
    Dim subjectIndex As Integer
    Dim restoreSubjectIndex As Integer
    Dim errorMessage As String
    Dim failedSubjectName As String
    Dim failedErrorMessage As String
    Dim savedRuleTexts(1 To MAX_SUBJECTS) As String

    If Not ReadRequiredDayCount(TextMonday.Text, "星期一", candidateDays(0)) Then Exit Sub
    If Not ReadRequiredDayCount(TextTuesday.Text, "星期二", candidateDays(1)) Then Exit Sub
    If Not ReadRequiredDayCount(TextWednesday.Text, "星期三", candidateDays(2)) Then Exit Sub
    If Not ReadRequiredDayCount(TextThursday.Text, "星期四", candidateDays(3)) Then Exit Sub
    If Not ReadRequiredDayCount(TextFriday.Text, "星期五", candidateDays(4)) Then Exit Sub
    If Not ReadWeekendDayCount(CheckSaturday.Value = vbChecked, TextSaturday.Text, "星期六", candidateDays(5)) Then Exit Sub
    If Not ReadWeekendDayCount(CheckSunday.Value = vbChecked, TextSunday.Text, "星期天", candidateDays(6)) Then Exit Sub

    For dayIndex = 0 To DAYS_PER_WEEK - 1
        If candidateDays(dayIndex) > candidateMaximum Then candidateMaximum = candidateDays(dayIndex)
        oldDays(dayIndex) = dailyLessonCounts(dayIndex)
    Next dayIndex
    For subjectIndex = 1 To subjectCount
        If subjects(subjectIndex).baseMaxPerDay > candidateMaximum Then
            MsgBox "课程 " & Trim$(subjects(subjectIndex).name) & " 的每天最多课时为 " & _
                   CStr(subjects(subjectIndex).baseMaxPerDay) & "，超过新日程中单日最大课节数 " & _
                   CStr(candidateMaximum) & "。请先在“更改信息”中调整该课程的每天最多课时。", _
                   vbExclamation, "日程设置"
            Exit Sub
        End If
    Next subjectIndex
    oldMaximum = num_of_classes
    oldSaturday = saturdayHasLessons
    oldSunday = sundayHasLessons
    For slotIndex = 0 To MAX_SLOTS - 1
        oldForbidden(slotIndex) = globalSlotForbidden(slotIndex)
    Next slotIndex
    For subjectIndex = 1 To subjectCount
        savedRuleTexts(subjectIndex) = Trim$(subjects(subjectIndex).remarkText)
    Next subjectIndex

    num_of_classes = candidateMaximum
    For dayIndex = 0 To DAYS_PER_WEEK - 1
        dailyLessonCounts(dayIndex) = candidateDays(dayIndex)
    Next dayIndex
    saturdayHasLessons = (candidateDays(5) > 0)
    sundayHasLessons = (candidateDays(6) > 0)
    If Not ApplyGlobalForbiddenSlots(TextGlobalForbidden.Text, errorMessage) Then
        num_of_classes = oldMaximum
        saturdayHasLessons = oldSaturday
        sundayHasLessons = oldSunday
        For dayIndex = 0 To DAYS_PER_WEEK - 1
            dailyLessonCounts(dayIndex) = oldDays(dayIndex)
        Next dayIndex
        For slotIndex = 0 To MAX_SLOTS - 1
            globalSlotForbidden(slotIndex) = oldForbidden(slotIndex)
        Next slotIndex
        MsgBox errorMessage, vbExclamation, "全局禁排时段无效"
        Exit Sub
    End If

    For subjectIndex = 1 To subjectCount
        If Not ApplyRemarkRules(subjects(subjectIndex), savedRuleTexts(subjectIndex), errorMessage) Then
            failedSubjectName = Trim$(subjects(subjectIndex).name)
            failedErrorMessage = errorMessage
            num_of_classes = oldMaximum
            saturdayHasLessons = oldSaturday
            sundayHasLessons = oldSunday
            For dayIndex = 0 To DAYS_PER_WEEK - 1
                dailyLessonCounts(dayIndex) = oldDays(dayIndex)
            Next dayIndex
            For slotIndex = 0 To MAX_SLOTS - 1
                globalSlotForbidden(slotIndex) = oldForbidden(slotIndex)
            Next slotIndex
            For restoreSubjectIndex = 1 To subjectCount
                Call ApplyRemarkRules(subjects(restoreSubjectIndex), savedRuleTexts(restoreSubjectIndex), errorMessage)
            Next restoreSubjectIndex
            MsgBox "课程 " & failedSubjectName & " 的规则与新的日程设置不兼容：" & failedErrorMessage, vbExclamation, "日程设置"
            Exit Sub
        End If
    Next subjectIndex

    dailyLessonCountConfirmed = True
    InvalidateScheduleResult
    RefreshScheduleDisplay
    Schedule_resize.Hide
    UpdateMainActionState
End Sub

Private Sub Command2_Click()
    Schedule_resize.Hide
End Sub

Private Sub Command3_Click()
    Dim fillCount As Integer

    If Not TryParsePositiveInteger(TextDefault.Text, fillCount) Or fillCount > MAX_PER_DAY Then
        MsgBox "快捷填充课节数应为 1 到 " & CStr(MAX_PER_DAY) & " 的整数。", vbExclamation, "日程设置"
        Exit Sub
    End If
    TextMonday.Text = CStr(fillCount)
    TextTuesday.Text = CStr(fillCount)
    TextWednesday.Text = CStr(fillCount)
    TextThursday.Text = CStr(fillCount)
    TextFriday.Text = CStr(fillCount)
    If CheckSaturday.Value = vbChecked Then TextSaturday.Text = CStr(fillCount)
    If CheckSunday.Value = vbChecked Then TextSunday.Text = CStr(fillCount)
End Sub

Private Sub CheckSaturday_Click()
    TextSaturday.Enabled = (CheckSaturday.Value = vbChecked)
End Sub

Private Sub CheckSunday_Click()
    TextSunday.Enabled = (CheckSunday.Value = vbChecked)
End Sub

Private Sub Form_Load()
    TextDefault.Text = CStr(num_of_classes)
    TextMonday.Text = CStr(dailyLessonCounts(0))
    TextTuesday.Text = CStr(dailyLessonCounts(1))
    TextWednesday.Text = CStr(dailyLessonCounts(2))
    TextThursday.Text = CStr(dailyLessonCounts(3))
    TextFriday.Text = CStr(dailyLessonCounts(4))
    TextSaturday.Text = CStr(dailyLessonCounts(5))
    TextSunday.Text = CStr(dailyLessonCounts(6))
    TextGlobalForbidden.Text = GetGlobalForbiddenSlotsText()
    CheckSaturday.Value = IIf(saturdayHasLessons, vbChecked, vbUnchecked)
    CheckSunday.Value = IIf(sundayHasLessons, vbChecked, vbUnchecked)
    CheckSaturday_Click
    CheckSunday_Click
End Sub
