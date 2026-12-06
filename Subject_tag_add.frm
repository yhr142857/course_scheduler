VERSION 5.00
Begin VB.Form Subject_tag_add
   Caption         =   "设置排课规则（单一班级课表）"
   ClientHeight    =   11280
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   10080
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   11280
   ScaleWidth      =   10080
   StartUpPosition =   3  '窗口缺省
   Begin VB.CommandButton Command2
      Caption         =   "取消"
      Height          =   615
      Left            =   5700
      TabIndex        =   9
      Top             =   10320
      Width           =   1335
   End
   Begin VB.CommandButton Command1
      Caption         =   "确定"
      Height          =   615
      Left            =   3960
      TabIndex        =   8
      Top             =   10320
      Width           =   1335
   End
   Begin VB.TextBox Text1
      BeginProperty Font
         Name            =   "新宋体"
         Size            =   10.5
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1740
      Left            =   360
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   7
      Top             =   8460
      Width           =   9360
   End
   Begin VB.ComboBox Combo1
      Height          =   300
      Left            =   2880
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   480
      Width           =   7080
   End
   Begin VB.Label Label7
      Caption         =   "填写规则（可留空；多条规则用“；”分隔，星期可写“周一”或数字 1）："
      Height          =   375
      Left            =   360
      TabIndex        =   6
      Top             =   8040
      Width           =   9360
   End
   Begin VB.Label Label6
      Caption         =   "软规则：优先星期=周二；优先课节=1,2；优先时段=周一-1。避免星期、避免课节、避免时段写法相同。指定惩罚=周三-4:15 会为该格指定最终费用 15；费用越小越优先。"
      Height          =   975
      Left            =   360
      TabIndex        =   5
      Top             =   6600
      Width           =   9360
      WordWrap        =   -1  'True
   End
   Begin VB.Label Label5
      Caption         =   "允许范围（硬限制）：允许星期=周二,周四；允许课节=5,6；允许时段=周五-3,周五-4。多个“允许”规则取交集；未落在允许范围中的格子一律不参与排课。"
      Height          =   975
      Left            =   360
      TabIndex        =   4
      Top             =   5160
      Width           =   9360
      WordWrap        =   -1  'True
   End
   Begin VB.Label Label4
      Caption         =   "固定与连堂：固定时段=周一-1 会强制该课程占用指定格；两个课程不能固定到同一格。偏好连堂=是 是软偏好：在不违反禁排、固定时段、每天最多和单一课表互斥的前提下，尽量安排相邻两节。"
      Height          =   1155
      Left            =   360
      TabIndex        =   3
      Top             =   3780
      Width           =   9360
      WordWrap        =   -1  'True
   End
   Begin VB.Label Label3
      Caption         =   "禁排（硬限制，绝不违反）：禁排星期=周一,周三 禁止整天；禁排课节=1,2 禁止每天第 1、2 节；禁排时段=周一-1,周三-4 禁止指定的“星期-课节”组合。三个禁排条件会叠加。"
      Height          =   1155
      Left            =   360
      TabIndex        =   2
      Top             =   2400
      Width           =   9360
      WordWrap        =   -1  'True
   End
   Begin VB.Label Label2
      Caption         =   "这是单一班级的一张课表：每个“星期 × 课节”格最多一门课程，不再出现“语文 / 数学”。普通、未指定偏好的可排格会在本次排课种子下获得 10～19 的随机费用；重排可得到不同但仍满足规则的结果。"
      Height          =   975
      Left            =   360
      TabIndex        =   10
      Top             =   1200
      Width           =   9360
      WordWrap        =   -1  'True
   End
   Begin VB.Label Label1
      Caption         =   "请选择要设置规则的科目："
      Height          =   375
      Left            =   360
      TabIndex        =   0
      Top             =   480
      Width           =   2415
   End
End
Attribute VB_Name = "Subject_tag_add"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()
    Dim subjectIndex As Integer
    Dim errorMessage As String

    subjectIndex = Combo1.ListIndex + 1
    If subjectIndex < 1 Or subjectIndex > subjectCount Then
        MsgBox "请选择要设置规则的科目。", vbExclamation, "提示"
        Exit Sub
    End If
    If Not ApplyRemarkRules(subjects(subjectIndex), Text1.Text, errorMessage) Then
        MsgBox errorMessage, vbExclamation, "规则无效"
        Exit Sub
    End If

    InvalidateScheduleResult
    RefreshSubjectGrid
    UpdateMainActionState
    Text1.Text = ""
    Combo1.ListIndex = -1
    Subject_tag_add.Hide
End Sub

Private Sub Combo1_Click()
    Dim subjectIndex As Integer

    subjectIndex = Combo1.ListIndex + 1
    If subjectIndex >= 1 And subjectIndex <= subjectCount Then
        Text1.Text = Trim$(subjects(subjectIndex).remarkText)
    End If
End Sub

Private Sub Command2_Click()
    Combo1.ListIndex = -1
    Text1.Text = ""
    Subject_tag_add.Hide
End Sub
