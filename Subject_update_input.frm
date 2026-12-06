VERSION 5.00
Begin VB.Form Subject_update_input 
   Caption         =   "修改科目信息"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   3810
   LinkTopic       =   "Form1"
   ScaleHeight     =   3015
   ScaleWidth      =   3810
   StartUpPosition =   3  '窗口缺省
   Begin VB.CommandButton Command2 
      Caption         =   "取消"
      Height          =   615
      Left            =   2160
      TabIndex        =   2
      Top             =   1680
      Width           =   855
   End
   Begin VB.CommandButton Command1 
      Caption         =   "确定"
      Height          =   615
      Left            =   720
      TabIndex        =   1
      Top             =   1680
      Width           =   855
   End
   Begin VB.TextBox Text1 
      Height          =   615
      Left            =   600
      TabIndex        =   0
      Top             =   360
      Width           =   2655
   End
End
Attribute VB_Name = "Subject_update_input"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Command1_Click()
    Dim subjectIndex As Integer
    Dim fieldIndex As Integer
    Dim subjectName As String
    Dim lessonCount As Integer
    Dim dailyLessonLimit As Integer

    subjectIndex = Subject_update.Combo1.ListIndex + 1
    fieldIndex = Subject_update.Combo2.ListIndex
    If subjectIndex < 1 Or subjectIndex > subjectCount Or fieldIndex < 0 Or fieldIndex > 2 Then
        MsgBox "编辑状态无效，请重新选择科目和项目。", vbExclamation, "提示"
        Exit Sub
    End If

    If fieldIndex = 0 Then
        subjectName = Trim$(Text1.Text)
        If Len(subjectName) = 0 Or Len(subjectName) > 32 Then
            MsgBox "科目名称不能为空且不能超过 32 个字符。", vbExclamation, "提示"
            Exit Sub
        End If
        subjects(subjectIndex).name = subjectName
        Subject_update.Combo1.List(subjectIndex - 1) = subjectName
        If subjectIndex - 1 < Subject_tag_add.Combo1.ListCount Then Subject_tag_add.Combo1.List(subjectIndex - 1) = subjectName
    ElseIf fieldIndex = 1 Then
        If Not TryParsePositiveInteger(Text1.Text, lessonCount) Then
            MsgBox "课时必须是 1 到 32767 之间的正整数。", vbExclamation, "提示"
            Exit Sub
        End If
        subjects(subjectIndex).amount = lessonCount
    Else
        If Not TryParsePositiveInteger(Text1.Text, dailyLessonLimit) Then
            MsgBox "每天最多课时必须是正整数。", vbExclamation, "提示"
            Exit Sub
        End If
        If dailyLessonLimit > num_of_classes Then
            MsgBox "每天最多课时不能超过当前每天的 " & CStr(num_of_classes) & " 节。", vbExclamation, "提示"
            Exit Sub
        End If
        subjects(subjectIndex).baseMaxPerDay = dailyLessonLimit
        subjects(subjectIndex).maxPerDay = dailyLessonLimit
    End If

    InvalidateScheduleResult
    RefreshSubjectGrid
    UpdateMainActionState
    Text1.Text = ""
    Subject_update_input.Hide
    Subject_update.Combo1.ListIndex = -1
    Subject_update.Combo2.ListIndex = -1
End Sub

Private Sub Command2_Click()
Text1.Text = ""
Subject_update_input.Hide

End Sub

Private Sub Text1_Click()
Text1.Text = ""
End Sub
