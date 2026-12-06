VERSION 5.00
Begin VB.Form ScheduleForm
   Caption         =   "课程表"
   ClientHeight    =   7665
   ClientLeft      =   5640
   ClientTop       =   2955
   ClientWidth     =   13830
   LinkTopic       =   "Form1"
   ScaleHeight     =   7665
   ScaleWidth      =   13830
   Begin VB.CommandButton Command2
      Caption         =   "返回"
      Height          =   735
      Left            =   11880
      TabIndex        =   2
      Top             =   2520
      Width           =   1455
   End
   Begin VB.CommandButton Command1
      Caption         =   "日程设置"
      Height          =   735
      Left            =   11880
      TabIndex        =   1
      Top             =   1320
      Width           =   1455
   End
   Begin VB.TextBox Schedule
      BeginProperty Font
         Name            =   "新宋体"
         Size            =   10.5
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   7185
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   0
      Top             =   120
      Width           =   11000
   End
End
Attribute VB_Name = "ScheduleForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()
    Schedule_resize.Show
End Sub

Private Sub Command2_Click()
    ScheduleForm.Hide
End Sub

Private Sub Form_Load()
    RenderSolverScheduleDisplay
End Sub
