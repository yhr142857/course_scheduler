VERSION 5.00
Begin VB.Form Subject_update
   Caption         =   "修改科目"
   ClientHeight    =   4245
   ClientLeft      =   5940
   ClientTop       =   4665
   ClientWidth     =   3045
   LinkTopic       =   "Form1"
   ScaleHeight     =   4245
   ScaleWidth      =   3045
   Begin VB.ComboBox Combo2
      Height          =   300
      ItemData        =   "Subject_update.frx":0000
      Left            =   360
      List            =   "Subject_update.frx":000D
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1560
      Width           =   2295
   End
   Begin VB.CommandButton Command1
      Caption         =   "确定"
      Height          =   615
      Left            =   960
      TabIndex        =   1
      Top             =   2400
      Width           =   975
   End
   Begin VB.ComboBox Combo1
      Height          =   300
      ItemData        =   "Subject_update.frx":002F
      Left            =   360
      List            =   "Subject_update.frx":0031
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   480
      Width           =   2295
   End
   Begin VB.Label Label2
      Caption         =   "请选择要修改的项目："
      Height          =   375
      Left            =   360
      TabIndex        =   4
      Top             =   1320
      Width           =   2295
   End
   Begin VB.Label Label1
      Caption         =   "请选择要修改的科目："
      Height          =   375
      Left            =   360
      TabIndex        =   3
      Top             =   240
      Width           =   2295
   End
End
Attribute VB_Name = "Subject_update"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Command1_Click()
    Dim operationIndex As Integer
    Dim chosenIndex As Integer
    Dim subjectIndex As Integer

    chosenIndex = Combo1.ListIndex
    operationIndex = Combo2.ListIndex
    If chosenIndex < 0 Then
        MsgBox "请选择要修改的科目！", vbExclamation, "提示"
        Exit Sub
    End If
    If operationIndex < 0 Then
        MsgBox "请选择要修改的项目！", vbExclamation, "提示"
        Exit Sub
    End If

    subjectIndex = chosenIndex + 1
    If subjectIndex < 1 Or subjectIndex > subjectCount Then
        MsgBox "所选科目已不存在，请重新选择。", vbExclamation, "提示"
        Combo1.ListIndex = -1
        Exit Sub
    End If

    If operationIndex >= 0 And operationIndex <= 2 Then
        If operationIndex = 0 Then
            Subject_update_input.Caption = "修改课程名称"
            Subject_update_input.Text1.Text = Trim$(subjects(subjectIndex).name)
        ElseIf operationIndex = 1 Then
            Subject_update_input.Caption = "修改每周课时"
            Subject_update_input.Text1.Text = CStr(subjects(subjectIndex).amount)
        Else
            Subject_update_input.Caption = "修改每天最多课时"
            Subject_update_input.Text1.Text = CStr(subjects(subjectIndex).baseMaxPerDay)
        End If
        Subject_update_input.Show
        Subject_update.Hide
        Exit Sub
    End If
    If operationIndex <> 3 Then
        MsgBox "未知的修改操作。", vbExclamation, "提示"
        Exit Sub
    End If

    If Not SubjectArrayDelete(subjectIndex) Then
        MsgBox "删除科目失败。", vbExclamation, "提示"
        Exit Sub
    End If

    RefreshSubjectGrid
    UpdateMainActionState

    If chosenIndex < Combo1.ListCount Then Combo1.RemoveItem chosenIndex
    If chosenIndex < Subject_tag_add.Combo1.ListCount Then Subject_tag_add.Combo1.RemoveItem chosenIndex
    Combo1.ListIndex = -1
    Combo2.ListIndex = -1
End Sub

Private Sub Form_Load()
    Combo2.Clear
    Combo2.AddItem "修改课程名称"
    Combo2.AddItem "修改每周课时"
    Combo2.AddItem "修改每天最多课时"
    Combo2.AddItem "删除课程"
End Sub
