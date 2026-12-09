VERSION 5.00
Begin VB.Form frmWebServer 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Google OAuth 2.0"
   ClientHeight    =   1980
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   4845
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
   ScaleHeight     =   1980
   ScaleWidth      =   4845
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   405
      Left            =   3360
      TabIndex        =   2
      Top             =   1365
      Width           =   1215
   End
   Begin VB.Timer tmrTimeOut 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   1050
      Top             =   1320
   End
   Begin VB.Timer Timer1 
      Interval        =   500
      Left            =   450
      Top             =   1320
   End
   Begin VB.Label lblTimer 
      BackStyle       =   0  'Transparent
      Caption         =   "Time remaining: 120s"
      ForeColor       =   &H80000011&
      Height          =   285
      Left            =   240
      TabIndex        =   1
      Top             =   840
      Width           =   3015
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Waiting For Authorization ..."
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   4335
   End
End
Attribute VB_Name = "frmWebServer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Function GetCurrentProcess Lib "kernel32.dll" () As Long
Private Declare Function DuplicateHandle Lib "kernel32" ( _
    ByVal hSourceProcessHandle As Long, _
    ByVal hSourceHandle As Long, _
    ByVal hTargetProcessHandle As Long, _
    lpTargetHandle As Long, _
    ByVal dwDesiredAccess As Long, _
    ByVal bInheritHandle As Long, _
    ByVal dwOptions As Long) As Long

Private Const DUPLICATE_SAME_ACCESS As Long = &H2

Dim DotCount As Long

Private WithEvents LocalServer As cAsyncSocket
Attribute LocalServer.VB_VarHelpID = -1
Private WithEvents Listener As cAsyncSocket
Attribute Listener.VB_VarHelpID = -1

Dim ParentForm As Form
Dim ListenPort As Long
Dim lTimeOut As Long
Dim lTickVal As Long
Dim m_RecvBuffer As String

Private Sub cmdCancel_Click()
    StopServer
    If Not (ParentForm Is Nothing) Then
        ParentForm.OAuthError "cancelled", "Authorization was cancelled by the user."
    End If
    Unload Me
End Sub

Private Sub Timer1_Timer()
    DotCount = DotCount + 1
    If DotCount > 3 Then
        DotCount = 0
    End If
    Label1.Caption = "Waiting For Authorization " & String$(DotCount, ".")
End Sub

' Start local loopback HTTP callback server bound to 127.0.0.1 only
Function StartServer(fParentForm As Form, ByVal lPort As Long, Optional ByVal TimeOutSeconds As Long = 120) As Boolean
    Dim sBindAddr As String

    Set ParentForm = fParentForm
    ListenPort = lPort
    m_RecvBuffer = vbNullString

    If TimeOutSeconds <= 0 Then TimeOutSeconds = 120
    lTickVal = 0
    lTimeOut = TimeOutSeconds
    lblTimer.Caption = "Time remaining: " & CStr(lTimeOut) & "s"
    tmrTimeOut.Enabled = True

    sBindAddr = "127.0.0.1"
    Set Listener = New cAsyncSocket

    With Listener
        .Close_
        If Not .Create(lPort, ucsSckStream, ucsSfdAll, sBindAddr) Then
            tmrTimeOut.Enabled = False
            ParentForm.OAuthError "9999", "Failure: Could not bind 127.0.0.1:" & CStr(lPort) & " (" & .GetErrorDescription(.LastError) & ")"
            Exit Function
        End If

        If Not .Listen(50) Then
            tmrTimeOut.Enabled = False
            ParentForm.OAuthError "9999", "Failure: Could not listen on 127.0.0.1:" & CStr(lPort) & " (" & .GetErrorDescription(.LastError) & ")"
            Exit Function
        End If
    End With

    StartServer = True
End Function

' Stop listening and client sockets
Function StopServer() As Boolean
    On Error Resume Next
    tmrTimeOut.Enabled = False
    Timer1.Enabled = False
    If Not (Listener Is Nothing) Then
        Listener.Close_
        Listener.ShutDown
    End If
    If Not (LocalServer Is Nothing) Then
        LocalServer.Close_
        LocalServer.ShutDown
    End If
    StopServer = True
    On Error GoTo 0
End Function

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    StopServer
    On Error Resume Next
    Set ParentForm = Nothing
    If frmGoogle.WindowState <> vbMinimized Then
        frmGoogle.Show
    End If
    On Error GoTo 0
End Sub

Private Sub Listener_OnAccept()
    Dim hDuplicate As Long

    m_RecvBuffer = vbNullString
    Set LocalServer = New cAsyncSocket
    If Not Listener.Accept(LocalServer, "127.0.0.1", ListenPort) Then
        If DuplicateHandle(GetCurrentProcess(), Listener.SocketHandle, GetCurrentProcess(), hDuplicate, 0, 0, DUPLICATE_SAME_ACCESS) = 0 Then
            Me.StopServer
            If Not (ParentForm Is Nothing) Then
                ParentForm.OAuthError "9999", "Warning: Unable to accept local connection! Please try again."
            End If
            Exit Sub
        End If

        Set LocalServer = New cAsyncSocket
        If Not LocalServer.Attach(hDuplicate) Then
            Me.StopServer
            If Not (ParentForm Is Nothing) Then
                ParentForm.OAuthError "9999", "Warning: Unable to attach local connection! Please try again."
            End If
        End If
    End If
End Sub

Private Sub Listener_OnError(ByVal ErrorCode As Long, ByVal EventMask As UcsAsyncSocketEventMaskEnum)
    If Not (ParentForm Is Nothing) Then
        ParentForm.OAuthError CStr(ErrorCode), "Listening Socket error!"
    End If
End Sub

Private Sub LocalServer_OnError(ByVal ErrorCode As Long, ByVal EventMask As UcsAsyncSocketEventMaskEnum)
    If Not (ParentForm Is Nothing) Then
        ParentForm.OAuthError CStr(ErrorCode), "Server Socket error!"
    End If
End Sub

Private Sub LocalServer_OnReceive()
    Dim Buff As String
    Dim lLineEnd As Long
    Dim sFirstLine As String
    Dim lSpace1 As Long
    Dim lSpace2 As Long
    Dim sTarget As String
    Dim lFrag As Long
    Dim sQuery As String
    Dim Params() As String
    Dim lEq As Long
    Dim sKey As String
    Dim sVal As String
    Dim X As Long
    Dim strCode As String
    Dim strState As String
    Dim strErrCode As String
    Dim strErrDesc As String
    Dim bError As Boolean
    Dim sHtml As String

    With LocalServer
        Do While .AvailableBytes > 0
            m_RecvBuffer = m_RecvBuffer & .ReceiveText()
        Loop
    End With

    ' Wait until the full HTTP request line and headers have arrived
    If InStr(1, m_RecvBuffer, "HTTP/1", vbTextCompare) = 0 Then Exit Sub
    If InStr(1, m_RecvBuffer, vbCrLf & vbCrLf) = 0 And InStr(1, m_RecvBuffer, vbLf & vbLf) = 0 Then Exit Sub

    Buff = m_RecvBuffer
    m_RecvBuffer = vbNullString

    If DEBUG_MODE And Not (ParentForm Is Nothing) Then
        ParentForm.DebugLog Buff
    End If

    lLineEnd = InStr(Buff, vbCr)
    If lLineEnd = 0 Then lLineEnd = InStr(Buff, vbLf)
    If lLineEnd > 1 Then
        sFirstLine = Left$(Buff, lLineEnd - 1)
    Else
        sFirstLine = Buff
    End If

    lSpace1 = InStr(sFirstLine, " ")
    If lSpace1 > 0 Then
        lSpace2 = InStr(lSpace1 + 1, sFirstLine, " ")
        If lSpace2 > lSpace1 Then
            sTarget = Mid$(sFirstLine, lSpace1 + 1, lSpace2 - lSpace1 - 1)
        End If
    End If

    ' Reply 404 to browser side requests like /favicon.ico and keep listening for the real /?code= callback
    If Left$(sTarget, 2) <> "/?" Then
        LocalServer.SendText "HTTP/1.1 404 Not Found" & vbCrLf & _
                             "Connection: Close" & vbCrLf & _
                             "Content-Length: 0" & vbCrLf & vbCrLf
        On Error Resume Next
        LocalServer.Close_
        On Error GoTo 0
        Exit Sub
    End If

    sQuery = Mid$(sTarget, 3)
    lFrag = InStr(sQuery, "#")
    If lFrag > 0 Then sQuery = Left$(sQuery, lFrag - 1)

    ' Decode each key and value after splitting on & so encoded & or = inside values won't break parsing
    If Len(sQuery) > 0 Then
        Params = Split(sQuery, "&")
        For X = LBound(Params) To UBound(Params)
            lEq = InStr(Params(X), "=")
            If lEq > 0 Then
                sKey = URLDecode(Left$(Params(X), lEq - 1))
                sVal = URLDecode(Mid$(Params(X), lEq + 1))
            Else
                sKey = URLDecode(Params(X))
                sVal = vbNullString
            End If

            Select Case sKey
                Case "code"
                    strCode = sVal
                Case "access_token"
                    strCode = sVal
                Case "state"
                    strState = sVal
                Case "error"
                    bError = True
                    strErrCode = sVal
                Case "error_description"
                    strErrDesc = sVal
            End Select
        Next X
    End If

    ' Reject callbacks whose state doesn't match the nonce we sent
    If Not ValidateOAuthState(strState) Then
        bError = True
        If Len(strErrCode) = 0 Then strErrCode = "invalid_state"
        If Len(strErrDesc) = 0 Then strErrDesc = "Invalid OAuth state parameter (possible CSRF mismatch)."
    End If

    If bError Or Len(strCode) = 0 Then
        sHtml = FileToString(App.Path & "\failure.html")
        If Len(sHtml) = 0 Then
            sHtml = "<html><body><h2>Authorization Failed</h2><p>You may close this window.</p></body></html>"
        End If
    Else
        sHtml = FileToString(App.Path & "\success.html")
        If Len(sHtml) = 0 Then
            sHtml = "<html><body><h2>Authorization Successful</h2><p>You may close this window.</p></body></html>"
        End If
    End If

    LocalServer.SendText "HTTP/1.1 200 OK" & vbCrLf & _
                         "Content-Type: text/html; charset=utf-8" & vbCrLf & _
                         "Connection: Close" & vbCrLf & _
                         "Content-Length: " & CStr(Len(sHtml)) & vbCrLf & _
                         vbCrLf & sHtml

    ' Close listener immediately while LocalServer flushes response
    On Error Resume Next
    tmrTimeOut.Enabled = False
    Listener.Close_
    On Error GoTo 0

    If Not bError And Len(strCode) > 0 Then
        If Not (ParentForm Is Nothing) Then
            ParentForm.OAuthTokenRecieved strCode
        End If
    Else
        If Len(strErrCode) = 0 Then strErrCode = "9999"
        If Len(strErrDesc) = 0 Then strErrDesc = "Unable to parse authorization code."
        If Not (ParentForm Is Nothing) Then
            ParentForm.OAuthError strErrCode, strErrDesc
        End If
    End If

    Unload Me
End Sub

Private Sub tmrTimeOut_Timer()
    Dim lRemaining As Long

    lTickVal = lTickVal + 1
    lRemaining = lTimeOut - lTickVal
    If lRemaining < 0 Then lRemaining = 0
    lblTimer.Caption = "Time remaining: " & CStr(lRemaining) & "s"

    If lTickVal >= lTimeOut Then
        StopServer
        If Not (ParentForm Is Nothing) Then
            ParentForm.OAuthError "timeout", "Authorization timed out waiting for browser callback."
        End If
        Unload Me
    End If
End Sub
