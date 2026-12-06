VERSION 5.00
Begin VB.Form InputForm 
   Caption         =   "数据文件设置"
   ClientHeight    =   4185
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6330
   LinkTopic       =   "Form1"
   ScaleHeight     =   4185
   ScaleWidth      =   6330
   StartUpPosition =   3  '窗口缺省
   Visible         =   0   'False
   Begin VB.CommandButton Command1 
      Caption         =   "开始导入"
      Height          =   495
      Left            =   4200
      TabIndex        =   2
      Top             =   1680
      Width           =   1335
   End
   Begin VB.TextBox Text2 
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Text            =   "输出表格路径："
      Top             =   720
      Width           =   5175
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   240
      TabIndex        =   0
      Text            =   "请选择输入表格："
      Top             =   240
      Width           =   5175
   End
End
Attribute VB_Name = "InputForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit



Private Sub Command1_Click()
    Dim exl As Object
    Dim xlbook As Object
    Dim xlsheet As Object
    Dim extensionName As String

    On Error GoTo OpenFailed
    inputPath = Trim$(Text1.Text)
    If Len(inputPath) = 0 Then
        MsgBox "请输入表格路径！", vbExclamation, "提示"
        Exit Sub
    End If
    If Dir$(inputPath) = "" Then
        MsgBox "找不到指定的表格文件。", vbExclamation, "提示"
        Exit Sub
    End If

    extensionName = LCase$(Mid$(inputPath, InStrRev(inputPath, ".")))
    If extensionName <> ".xls" And extensionName <> ".xlsx" Then
        MsgBox "请选择 .xls 或 .xlsx 文件。", vbExclamation, "提示"
        Exit Sub
    End If

    Set exl = CreateObject("Excel.Application")
    Set xlbook = exl.Workbooks.Open(inputPath)
    Set xlsheet = xlbook.Worksheets(1)
    exl.Visible = True
    InputForm.Hide
    Exit Sub

OpenFailed:
    MsgBox "无法打开该表格。请确认已安装 Microsoft Excel，且文件未损坏、未被占用。", vbExclamation, "打开失败"
    On Error Resume Next
    If Not xlbook Is Nothing Then xlbook.Close False
    If Not exl Is Nothing Then exl.Quit
    Set xlsheet = Nothing
    Set xlbook = Nothing
    Set exl = Nothing
End Sub

Private Sub Text1_Change()
inputPath = Text1.Text
End Sub

Private Sub Text1_click()
    Dim selectedPath As String
    selectedPath = InputBox("请输入 Excel 文件的完整路径（.xls 或 .xlsx）：", "选择输入文件", Text1.Text)
    If Len(Trim$(selectedPath)) > 0 Then
        Text1.Text = Trim$(selectedPath)
    End If

End Sub

Private Sub Text2_Change()
outputPath = Text2.Text
End Sub

Private Sub Text2_click()
    Dim shellapp As Object
    Dim folder As Object

    On Error GoTo BrowseFailed
    Set shellapp = CreateObject("Shell.Application")
    Set folder = shellapp.BrowseForFolder(Me.hWnd, "请选择文件夹：", 0, 17)
    If Not folder Is Nothing Then Text2.Text = folder.Self.Path
    Set folder = Nothing
    Set shellapp = Nothing
    Exit Sub

BrowseFailed:
    MsgBox "无法打开文件夹选择窗口。", vbExclamation, "提示"
    On Error Resume Next
    Set folder = Nothing
    Set shellapp = Nothing


End Sub
