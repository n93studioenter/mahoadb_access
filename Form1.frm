VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "ComDlg32.OCX"
Begin VB.Form Form1 
   Caption         =   "Encryption DB"
   ClientHeight    =   705
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   5895
   LinkTopic       =   "Form1"
   ScaleHeight     =   705
   ScaleWidth      =   5895
   StartUpPosition =   2  'CenterScreen
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   6240
      Top             =   120
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton btnImport 
      Caption         =   "Import"
      Height          =   375
      Left            =   360
      TabIndex        =   0
      Top             =   240
      Width           =   5415
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Function CheckPassword(dataPath As String, password As String, ByRef database As database) As Boolean
    On Error Resume Next    ' B? qua l?i t?m th?i
    Set database = DBEngine.OpenDatabase(dataPath, True, False, ";PWD=" & password)

    If Err.Number <> 0 Then
        CheckPassword = False    ' M?t kh?u không dúng
        Err.Clear    ' Xóa l?i
    Else
        CheckPassword = True    ' M?t kh?u dúng
    End If

    On Error GoTo 0    ' B? qua ch? d? x? lý l?i
End Function
Private Sub btnImport_Click()
    Dim pDataPath As String
    Dim oldPassword As String
    Dim newpassword As String
    Dim db As DAO.database

    With CommonDialog1
        .Filter = "Access Files (*.mdb)|*.mdb"
        .ShowOpen
        If .FileName = "" Then
            MsgBox "B?n chua ch?n t?p.", vbExclamation
            Exit Sub
        End If
        pDataPath = .FileName
    End With

    oldPassword = Chr(8) + Chr(13) + Chr(27) + Chr(27) + Chr(8) + Chr(13) + Chr(27) + Chr(27) + Chr(8) + Chr(8) + Chr(13) + Chr(13)
    Dim macdinh As Boolean
    macdinh = False
    Dim oldp As String
    'Kiem tra xem có phai la vb voi passwod mac dinh
    If CheckPassword(pDataPath, oldPassword, db) Then
        macdinh = True
        oldp = oldPassword
    Else

        While macdinh = False
            oldp = InputBox("Nhap mat khau cu", "Nhap mat khau cu", "")

            'Kiem tra nhap dung pass chua
            If CheckPassword(pDataPath, oldp, db) Then
                macdinh = True
            Else
                macdinh = False
            End If
        Wend
    End If


    'Nhap mat khau moi
    Dim defaultPassword As String
    defaultPassword = "1@35^7*9)1"
    newpassword = InputBox("Nhap mat khau moi", "Nhap mat khau moi", defaultPassword)

    If newpassword = "" Then
        db.newpassword oldp, oldPassword
        newpassword = oldPassword

    Else
        db.newpassword oldp, newpassword
    End If

    Set db = DBEngine.OpenDatabase(pDataPath, False, False, ";PWD=" & newpassword)
    If Err.Number <> 0 Then
        MsgBox "Ð?i m?t kh?u không thành công. Vui lòng ki?m tra l?i m?t kh?u m?i.", vbExclamation
    Else
        MsgBox "Doi mat khau thanh cong!", vbInformation
    End If
    Set db = Nothing
End Sub
