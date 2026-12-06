VERSION 5.00
Begin VB.Form SubjectForm 
   Caption         =   "科目管理"
   ClientHeight    =   4605
   ClientLeft      =   4725
   ClientTop       =   3570
   ClientWidth     =   10050
   LinkTopic       =   "Form1"
   ScaleHeight     =   4605
   ScaleWidth      =   10050
   Begin VB.CommandButton Command4 
      Caption         =   "完成"
      Height          =   495
      Left            =   8640
      TabIndex        =   4
      Top             =   3000
      Width           =   1095
   End
   Begin VB.CommandButton Command3 
      Caption         =   "设置排课规则"
      Height          =   495
      Left            =   8640
      TabIndex        =   3
      Top             =   2280
      Width           =   1095
   End
   Begin VB.CommandButton Command2 
      Caption         =   "更改信息"
      Height          =   495
      Left            =   8640
      TabIndex        =   2
      Top             =   1560
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      Caption         =   "添加科目"
      Height          =   495
      Left            =   8640
      TabIndex        =   1
      Top             =   840
      Width           =   1095
   End
   Begin VB.TextBox Grid 
      BeginProperty Font 
         Name            =   "新宋体"
         Size            =   10.5
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3855
      Left            =   0
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   0
      Top             =   360
      Width           =   8415
   End
End
Attribute VB_Name = "SubjectForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Command1_Click()
Subject_add.Show

End Sub

Private Sub Command2_Click()
Subject_update.Show

End Sub

Private Sub Command3_Click()
Subject_tag_add.Show
End Sub

Private Sub Command4_Click()
SubjectForm.Hide
End Sub

Private Sub Form_Load()
RefreshSubjectGrid
End Sub
