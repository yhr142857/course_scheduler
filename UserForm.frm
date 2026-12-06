VERSION 5.00
Begin VB.Form UserForm 
   Caption         =   "排课系统"
   ClientHeight    =   6960
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   12480
   LinkTopic       =   "Form1"
   ScaleHeight     =   6960
   ScaleWidth      =   12480
   StartUpPosition =   3  '窗口缺省
   Begin VB.CommandButton Command4 
      Caption         =   "开始排课"
      Enabled         =   0   'False
      Height          =   855
      Left            =   7920
      TabIndex        =   3
      Top             =   1080
      Width           =   1815
    End
   Begin VB.CommandButton Command5 
      Caption         =   "输出表格"
      Enabled         =   0   'False
      Height          =   855
      Left            =   10080
      TabIndex        =   4
      Top             =   1080
      Width           =   1815
   End
   Begin VB.CommandButton Command3 
      Caption         =   "日程设置"
      Height          =   855
      Left            =   3120
      TabIndex        =   2
      Top             =   1080
      Width           =   1815
   End
   Begin VB.CommandButton Command2 
      Caption         =   "科目设置"
      Enabled         =   0   'False
      Height          =   855
      Left            =   5520
      TabIndex        =   1
      ToolTipText     =   "设置科目的名称，课时，安排等"
      Top             =   1080
      Width           =   1815
   End
   Begin VB.CommandButton Command1 
      Caption         =   "文件导入（已禁用）"
      Enabled         =   0   'False
      Height          =   855
      Left            =   840
      TabIndex        =   0
      Top             =   1080
      Width           =   1695
   End
End
Attribute VB_Name = "UserForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Command1_Click()
InputForm.Show

End Sub

Private Sub Command2_Click()
SubjectForm.Show

End Sub

Private Sub Command3_Click()
ScheduleForm.Show

End Sub

Private Sub Command4_Click()
    Dim resultMessage As String

    InvalidateScheduleResult
    UpdateMainActionState
    If RunScheduleSolver(resultMessage) Then
        UpdateMainActionState
        ScheduleForm.Show
        RenderSolverScheduleDisplay
        If solverLastStatus = 1 Then
            MsgBox "已生成部分课表：" & resultMessage, vbExclamation, "排课结果"
        Else
            MsgBox "排课完成。", vbInformation, "排课结果"
        End If
    Else
        MsgBox "排课失败：" & resultMessage, vbExclamation, "排课结果"
    End If
End Sub

Private Sub Command5_Click()
    Dim selectedPath As String
    Dim errorMessage As String
    Dim shellApp As Object
    Dim selectedFolder As Object
    Dim fileName As String

    If Not solverHasResult Then
        MsgBox "请先成功完成排课，再输出表格。", vbExclamation, "输出表格"
        Exit Sub
    End If

    On Error GoTo BrowseFailed
    Set shellApp = CreateObject("Shell.Application")
    Set selectedFolder = shellApp.BrowseForFolder(Me.hWnd, "请选择课程表输出文件夹：", 0, 17)
    If selectedFolder Is Nothing Then GoTo CleanUp

    fileName = "课程表_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & _
               Right$("000" & CStr(CLng(Int((Timer - Int(Timer)) * 1000))), 3) & ".csv"
    selectedPath = selectedFolder.Self.Path & "\" & fileName

    If ExportScheduleCsv(selectedPath, errorMessage) Then
        outputPath = selectedPath
        MsgBox "课程表已输出到：" & vbCrLf & selectedPath, vbInformation, "输出表格"
    Else
        MsgBox "输出失败：" & errorMessage, vbExclamation, "输出表格"
    End If
CleanUp:
    On Error Resume Next
    Set selectedFolder = Nothing
    Set shellApp = Nothing
    Exit Sub

BrowseFailed:
    MsgBox "无法打开输出文件夹选择窗口。", vbExclamation, "输出表格"
    Resume CleanUp
End Sub

Private Sub Form_Load()
    InitSubjectArray
    InitializeScheduleCalendar 6
    dailyLessonCountConfirmed = False
    Command1.Enabled = False
    UpdateMainActionState

End Sub
