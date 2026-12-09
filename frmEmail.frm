VERSION 5.00
Begin VB.Form frmEmail 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Send Email"
   ClientHeight    =   7260
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   6870
   BeginProperty Font 
      Name            =   "Segoe UI"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7260
   ScaleWidth      =   6870
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSend 
      Caption         =   "Send"
      Height          =   495
      Left            =   4875
      TabIndex        =   11
      Top             =   6540
      Width           =   1815
   End
   Begin VB.PictureBox Picture1 
      Height          =   5850
      Left            =   150
      ScaleHeight     =   5790
      ScaleWidth      =   6480
      TabIndex        =   0
      Top             =   525
      Width           =   6540
      Begin VB.CommandButton cmdRemoveAttach 
         Caption         =   "Remove"
         Height          =   375
         Left            =   5115
         TabIndex        =   10
         Top             =   5295
         Width           =   1275
      End
      Begin VB.CommandButton cmdAddAttach 
         Caption         =   "Add..."
         Height          =   375
         Left            =   5115
         TabIndex        =   9
         Top             =   4845
         Width           =   1275
      End
      Begin VB.ListBox lstAttachments 
         Height          =   825
         Left            =   75
         TabIndex        =   8
         Top             =   4845
         Width           =   4950
      End
      Begin VB.CheckBox chkHtml 
         Caption         =   "Send as HTML"
         Height          =   285
         Left            =   4650
         TabIndex        =   7
         Top             =   2460
         Width           =   1740
      End
      Begin VB.TextBox EmailCC 
         Height          =   390
         Left            =   75
         TabIndex        =   5
         Top             =   1170
         Width           =   6315
      End
      Begin VB.TextBox EmailAddress 
         Height          =   390
         Left            =   75
         TabIndex        =   1
         Text            =   "anyone@gmail.com"
         Top             =   375
         Width           =   6315
      End
      Begin VB.TextBox EmailSubject 
         Height          =   390
         Left            =   75
         TabIndex        =   2
         Text            =   "GMail Using OAuth 2.0 Example"
         Top             =   1965
         Width           =   6315
      End
      Begin VB.TextBox EmailMessage 
         Height          =   1680
         Left            =   75
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   3
         Top             =   2760
         Width           =   6315
      End
      Begin VB.Label LabelAttach 
         BackStyle       =   0  'Transparent
         Caption         =   "Attachments"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9.75
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   75
         TabIndex        =   12
         Top             =   4545
         Width           =   3090
      End
      Begin VB.Label LabelCC 
         BackStyle       =   0  'Transparent
         Caption         =   "CC (optional)"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9.75
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   75
         TabIndex        =   13
         Top             =   870
         Width           =   3090
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "Recipient"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9.75
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   75
         TabIndex        =   14
         Top             =   75
         Width           =   3090
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Subject"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9.75
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   75
         TabIndex        =   15
         Top             =   1665
         Width           =   3090
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "Message"
         BeginProperty Font 
            Name            =   "Segoe UI Semibold"
            Size            =   9.75
            Charset         =   0
            Weight          =   600
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   75
         TabIndex        =   6
         Top             =   2460
         Width           =   3090
      End
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Send Email"
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   225
      TabIndex        =   4
      Top             =   150
      Width           =   2040
   End
End
Attribute VB_Name = "frmEmail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Compose and send an email (plain text or HTML, with optional CC and file attachments)

Private m_Attachments As Collection

' Pick a file and track both its full path (for reading bytes) and short name (for display)
Private Sub cmdAddAttach_Click()
    Dim sPath As String
    Dim sName As String
    Dim lSlash As Long

    sPath = BrowseForFile(Me.hWnd, "Select Attachment")
    If Len(sPath) > 0 And FileExist(sPath) Then
        m_Attachments.Add sPath
        lSlash = InStrRev(sPath, "\")
        If lSlash > 0 Then
            sName = Mid$(sPath, lSlash + 1)
        Else
            sName = sPath
        End If
        lstAttachments.AddItem sName
    End If
End Sub

' Remove the selected file from both the listbox and the path collection (ListBox is 0-based, Collection is 1-based)
Private Sub cmdRemoveAttach_Click()
    Dim lIdx As Long

    lIdx = lstAttachments.ListIndex
    If lIdx >= 0 Then
        lstAttachments.RemoveItem lIdx
        m_Attachments.Remove lIdx + 1
    End If
End Sub

Private Sub cmdSend_Click()
    Dim strRaw As String

    If Len(Trim$(EmailAddress.Text)) = 0 Then
        MsgBox "Please enter a recipient email address.", vbExclamation
        EmailAddress.SetFocus
        Exit Sub
    End If

    If Len(Trim$(EmailSubject.Text)) = 0 Then
        MsgBox "Please enter a subject.", vbExclamation
        EmailSubject.SetFocus
        Exit Sub
    End If

    ' Disable Send while WinHTTP posts the message so the user doesn't double-send
    cmdSend.Enabled = False
    Screen.MousePointer = vbHourglass
    DoEvents

    strRaw = CreateGmail( _
        EmailAddress.Text, _
        EmailSubject.Text, _
        EmailMessage.Text, _
        EmailCC.Text, _
        (chkHtml.value = vbChecked), _
        m_Attachments)

    If Len(strRaw) = 0 Then
        Screen.MousePointer = vbDefault
        cmdSend.Enabled = True
        MsgBox "Failed to create raw email!", vbCritical
        Exit Sub
    End If

    If SendGmail("me", strRaw) Then
        Screen.MousePointer = vbDefault
        cmdSend.Enabled = True
        frmGoogle.GOOGLE_USER_TOKEN.Text = LoadToken("GOOGLE_USER_TOKEN")
        frmGoogle.UpdateStatus
        MsgBox "Email successfully sent!", vbInformation
        Unload Me
    Else
        Screen.MousePointer = vbDefault
        cmdSend.Enabled = True
        frmGoogle.UpdateStatus
        MsgBox "Email send failed!" & vbCrLf & vbCrLf & LastError, vbCritical
    End If
End Sub

Private Sub Form_Load()
    Dim ctlGeneric As Control

    Set m_Attachments = New Collection

    For Each ctlGeneric In Me.Controls
        If TypeOf ctlGeneric Is TextBox Then
            ctlGeneric.Text = LoadToken(ctlGeneric.Name, ctlGeneric.Text)
        End If
    Next

    If Len(Trim$(EmailMessage.Text)) = 0 Then
        EmailMessage.Text = "Hello from VB6 using Google OAuth 2.0 and the Gmail REST API!"
    End If
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Dim ctlGeneric As Control

    For Each ctlGeneric In Me.Controls
        If TypeOf ctlGeneric Is TextBox Then
            SaveToken ctlGeneric.Name, ctlGeneric.Text
        End If
    Next

    If frmGoogle.WindowState <> vbMinimized Then
        frmGoogle.Show
    End If
End Sub
