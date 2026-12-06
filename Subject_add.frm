VERSION 5.00
Begin VB.Form Subject_add 
   Caption         =   "添加科目"
   ClientHeight    =   3855
   ClientLeft      =   8700
   ClientTop       =   4665
   ClientWidth     =   4560
   LinkTopic       =   "Form1"
   ScaleHeight     =   3855
   ScaleWidth      =   4560
   Begin VB.TextBox Text3 
      Height          =   495
      Left            =   2640
      TabIndex        =   5
      Top             =   1680
      Width           =   1335
   End
   Begin VB.CommandButton Command2 
      Caption         =   "取消"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   14.25
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   2520
      TabIndex        =   7
      Top             =   2640
      Width           =   975
   End
   Begin VB.CommandButton Command1 
      Caption         =   "确定"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   14.25
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   840
      TabIndex        =   6
      Top             =   2640
      Width           =   975
   End
   Begin VB.TextBox Text2 
      Height          =   495
      Left            =   2640
      TabIndex        =   3
      Top             =   960
      Width           =   1335
   End
   Begin VB.TextBox Text1 
      Height          =   495
      Left            =   2640
      TabIndex        =   1
      Top             =   240
      Width           =   1335
   End
   Begin VB.Label Label2 
      Caption         =   "请设置科目学时："
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   14.25
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   1080
      Width           =   2295
   End
   Begin VB.Label Label3 
      Caption         =   "每天最多课时："
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   14.25
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   4
      Top             =   1800
      Width           =   2295
   End
   Begin VB.Label Label1 
      Caption         =   "请输入科目名称："
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   14.25
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   2295
   End
End
Attribute VB_Name = "Subject_add"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Command1_Click()
    Dim temp As Subject
    Dim subjectName As String
    Dim lessonCount As Integer
    Dim dailyLessonLimit As Integer

    subjectName = Trim$(Text1.Text)
    If Len(subjectName) = 0 Then
        MsgBox "请输入科目名称！", vbExclamation, "提示"
        Exit Sub
    End If
    If Len(subjectName) > 32 Then
        MsgBox "科目名称不能超过 32 个字符。", vbExclamation, "提示"
        Exit Sub
    End If
    If Not TryParsePositiveInteger(Text2.Text, lessonCount) Then
        MsgBox "课时必须是 1 到 32767 之间的正整数。", vbExclamation, "提示"
        Exit Sub
    End If
    If Not TryParsePositiveInteger(Text3.Text, dailyLessonLimit) Then
        MsgBox "每天最多课时必须是正整数。", vbExclamation, "提示"
        Exit Sub
    End If
    If dailyLessonLimit > num_of_classes Then
        MsgBox "每天最多课时不能超过当前每天的 " & CStr(num_of_classes) & " 节。", vbExclamation, "提示"
        Exit Sub
    End If

    InitSubject temp
    temp.name = subjectName
    temp.amount = lessonCount
    temp.baseMaxPerDay = dailyLessonLimit
    temp.maxPerDay = dailyLessonLimit
    If Not SubjectArrayAdd(temp) Then
        MsgBox "科目数量已达到上限。", vbExclamation, "提示"
        Exit Sub
    End If

    RefreshSubjectGrid
    UpdateMainActionState

    Subject_update.Combo1.AddItem temp.name
    Subject_tag_add.Combo1.AddItem temp.name
    Text1.Text = ""
    Text2.Text = ""
    Text3.Text = ""
    Subject_add.Hide
End Sub

Private Sub Command2_Click()
Text1.Text = ""
Text2.Text = ""
Text3.Text = ""
Subject_add.Hide

End Sub
