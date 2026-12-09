VERSION 5.00
Begin VB.Form frmGoogle 
   Caption         =   "Google OAuth 2.0 Example"
   ClientHeight    =   6825
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6840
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
   ScaleHeight     =   6825
   ScaleWidth      =   6840
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdReloadEnv 
      Caption         =   "Reload env.json"
      Height          =   435
      Left            =   3240
      TabIndex        =   22
      Top             =   120
      Width           =   1845
   End
   Begin VB.CommandButton cmdClearDebug 
      Caption         =   "Clear Log"
      Height          =   375
      Left            =   13050
      TabIndex        =   19
      Top             =   150
      Width           =   1365
   End
   Begin VB.CommandButton cmdRevoke 
      Caption         =   "Revoke / Sign Out"
      Height          =   435
      Left            =   3375
      TabIndex        =   18
      Top             =   6240
      Width           =   3130
   End
   Begin VB.CommandButton cmdRefresh 
      Caption         =   "Refresh Token"
      Height          =   435
      Left            =   105
      TabIndex        =   17
      Top             =   6240
      Width           =   3120
   End
   Begin VB.CheckBox chkShowSecrets 
      Caption         =   "Show secrets / tokens"
      Height          =   285
      Left            =   4080
      TabIndex        =   16
      Top             =   1110
      Width           =   2425
   End
   Begin VB.TextBox GOOGLE_CLIENT_SECRET 
      Height          =   390
      IMEMode         =   3  'DISABLE
      Left            =   105
      PasswordChar    =   "*"
      TabIndex        =   15
      Top             =   1425
      Width           =   6400
   End
   Begin VB.CommandButton cmdDebug 
      Caption         =   "Debug >>"
      Height          =   435
      Left            =   5160
      TabIndex        =   14
      Top             =   120
      Width           =   1365
   End
   Begin VB.TextBox txtDebug 
      Height          =   6075
      Left            =   7050
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   12
      Top             =   540
      Width           =   7365
   End
   Begin VB.CommandButton cmdSendEmail 
      Caption         =   "Send Email"
      Height          =   495
      Left            =   3855
      TabIndex        =   11
      Top             =   5625
      Width           =   2650
   End
   Begin VB.TextBox GOOGLE_REDIRECT_URI 
      Height          =   390
      Left            =   105
      TabIndex        =   9
      Text            =   "http://localhost:8888"
      Top             =   4725
      Width           =   6400
   End
   Begin VB.CommandButton cmdLaunchOauth 
      Caption         =   "Launch OAuth 2.0 Browser Request"
      Height          =   495
      Left            =   105
      TabIndex        =   8
      Top             =   5625
      Width           =   3615
   End
   Begin VB.TextBox GOOGLE_SCOPES 
      Height          =   390
      Left            =   105
      TabIndex        =   6
      Text            =   "https://www.googleapis.com/auth/gmail.send"
      Top             =   3900
      Width           =   6400
   End
   Begin VB.TextBox GOOGLE_REFRESH_TOKEN 
      Height          =   390
      IMEMode         =   3  'DISABLE
      Left            =   105
      PasswordChar    =   "*"
      TabIndex        =   4
      Top             =   3075
      Width           =   6400
   End
   Begin VB.TextBox GOOGLE_USER_TOKEN 
      Height          =   390
      IMEMode         =   3  'DISABLE
      Left            =   105
      PasswordChar    =   "*"
      TabIndex        =   2
      Top             =   2250
      Width           =   6400
   End
   Begin VB.TextBox GOOGLE_CLIENT_ID 
      Height          =   390
      Left            =   105
      TabIndex        =   0
      Top             =   600
      Width           =   6400
   End
   Begin VB.Label lblStatus 
      BackStyle       =   0  'Transparent
      Caption         =   "Status: Not authorized"
      Height          =   285
      Left            =   105
      TabIndex        =   20
      Top             =   5235
      Width           =   6405
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "App Secret"
      Height          =   285
      Left            =   105
      TabIndex        =   13
      Top             =   1110
      Width           =   3090
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Debug Log:"
      Height          =   285
      Left            =   7050
      TabIndex        =   10
      Top             =   225
      Width           =   2340
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Redirect URI"
      Height          =   285
      Left            =   105
      TabIndex        =   7
      Top             =   4410
      Width           =   3090
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Access Scopes"
      Height          =   285
      Left            =   105
      TabIndex        =   5
      Top             =   3585
      Width           =   3090
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Refresh Token"
      Height          =   285
      Left            =   105
      TabIndex        =   3
      Top             =   2760
      Width           =   3090
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "User Access Token"
      Height          =   285
      Left            =   105
      TabIndex        =   1
      Top             =   1935
      Width           =   3090
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "App Credential Token (Client ID)"
      Height          =   285
      Left            =   105
      TabIndex        =   21
      Top             =   285
      Width           =   3300
   End
End
Attribute VB_Name = "frmGoogle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Main form for the Google OAuth 2.0 + Gmail API example.
' Core modules: frmGoogle, frmEmail, frmWebServer, modGoogle, modCrypto, modHelper, JSonFast, JSonWrite.
'
' Basic OAuth 2.0 flow:
' 1) Open Google's consent page in the user's default browser
' 2) Catch the localhost redirect in frmWebServer to grab the one-time auth code
' 3) Trade that auth code for a short-lived access token and a long-lived refresh token
' 4) Use the access token to call the Gmail API, refreshing automatically when it expires

Private m_CollapsedWidth As Single

Private Sub chkShowSecrets_Click()
    ApplySecretMask
End Sub

' Hide secrets and tokens behind '*' unless the user asks to view them
Private Sub ApplySecretMask()
    Dim sMask As String

    If chkShowSecrets.value = vbChecked Then
        sMask = vbNullString
    Else
        sMask = "*"
    End If

    GOOGLE_CLIENT_SECRET.PasswordChar = sMask
    GOOGLE_USER_TOKEN.PasswordChar = sMask
    GOOGLE_REFRESH_TOKEN.PasswordChar = sMask
End Sub

Private Sub cmdClearDebug_Click()
    txtDebug.Text = vbNullString
End Sub

' Toggle the side debug panel open or closed
Private Sub cmdDebug_Click()
    DEBUG_MODE = Not DEBUG_MODE
    If DEBUG_MODE Then
        Me.Width = 14910
        cmdDebug.Caption = "Debug <<"
    Else
        Me.Width = m_CollapsedWidth
        cmdDebug.Caption = "Debug >>"
    End If
End Sub

' Start the temporary local web server and open Google's sign-in page
Private Sub cmdLaunchOauth_Click()
    Dim WebServer As frmWebServer
    Dim sRedirect As String
    Dim sUrl As String
    Dim lColon As Long
    Dim lPort As Long

    If Len(Trim$(GOOGLE_CLIENT_ID.Text)) = 0 Then
        MsgBox "Please enter your Google Client ID (or load env.json).", vbExclamation
        Exit Sub
    End If

    If Len(Trim$(GOOGLE_REDIRECT_URI.Text)) = 0 Then
        MsgBox "Please enter a Redirect URI (for example, http://localhost:8888).", vbExclamation
        Exit Sub
    End If

    ' Save form values first so RequestToken reads whatever the user typed
    SaveFormFields

    ' Pull the port number out of http://localhost:8888
    sRedirect = Trim$(GOOGLE_REDIRECT_URI.Text)
    Do While Right$(sRedirect, 1) = "/"
        sRedirect = Left$(sRedirect, Len(sRedirect) - 1)
    Loop

    lColon = InStrRev(sRedirect, ":")
    If lColon > 6 Then
        lPort = CLng(Val(Trim$(Mid$(sRedirect, lColon + 1))))
    End If
    If lPort <= 0 Then lPort = 80

    Set WebServer = New frmWebServer
    Load WebServer
    If Not WebServer.StartServer(Me, lPort, 120) Then
        Unload WebServer
        Set WebServer = Nothing
        Exit Sub
    End If
    WebServer.Show , Me

    sUrl = BuildAuthUrl(GOOGLE_CLIENT_ID.Text, GOOGLE_REDIRECT_URI.Text, GOOGLE_SCOPES.Text)
    If DEBUG_MODE Then DebugLog "Auth URL:" & vbCrLf & sUrl

    If Not LaunchDefaultBrowser(sUrl) Then
        MsgBox "Failed to launch browser for authorization!", vbCritical
        Unload WebServer
        Set WebServer = Nothing
    End If
End Sub

' Manually exchange the stored refresh token for a fresh access token
Private Sub cmdRefresh_Click()
    SaveFormFields
    Screen.MousePointer = vbHourglass
    If RefreshToken() Then
        GOOGLE_USER_TOKEN.Text = LoadToken("GOOGLE_USER_TOKEN")
        UpdateStatus
        Screen.MousePointer = vbDefault
        MsgBox "Access token refreshed.", vbInformation
    Else
        UpdateStatus
        Screen.MousePointer = vbDefault
        MsgBox "Failed to refresh token: " & LastError, vbCritical
    End If
End Sub

' Reload Client ID, Client Secret, Redirect URI, and endpoints from env.json
Private Sub cmdReloadEnv_Click()
    Dim sEnvPath As String
    Dim sClientId As String
    Dim sClientSecret As String
    Dim sRedirectUri As String

    sEnvPath = App.path & "\env.json"
    If Dir$(sEnvPath) = vbNullString Then
        MsgBox "env.json was not found in:" & vbCrLf & App.path, vbExclamation
        Exit Sub
    End If

    If Len(Trim$(GOOGLE_CLIENT_ID.Text)) > 0 Then
        If MsgBox("Reload credentials from env.json and clear any existing tokens?", vbQuestion Or vbYesNo, "Reload env.json") <> vbYes Then
            Exit Sub
        End If
    End If

    If Not LoadEnvJson(sEnvPath, sClientId, sClientSecret, sRedirectUri, GOOGLE_OAUTH_ENDPOINT, GOOGLE_TOKEN_ENDPOINT) Then
        MsgBox LastError, vbCritical
        Exit Sub
    End If

    ClearSavedTokens
    GOOGLE_CLIENT_ID.Text = sClientId
    GOOGLE_CLIENT_SECRET.Text = sClientSecret
    If Len(sRedirectUri) > 0 Then
        GOOGLE_REDIRECT_URI.Text = sRedirectUri
    End If
    GOOGLE_USER_TOKEN.Text = vbNullString
    GOOGLE_REFRESH_TOKEN.Text = vbNullString

    SaveFormFields
    UpdateStatus
    MsgBox "Loaded credentials from env.json. Click Launch OAuth 2.0 Browser Request to sign in.", vbInformation
End Sub

' Revoke the token with Google and wipe local cached tokens
Private Sub cmdRevoke_Click()
    Dim sTokenToRevoke As String
    Dim bOk As Boolean

    If MsgBox("Revoke the current Google tokens and clear them from local storage?", vbQuestion Or vbYesNo, "Revoke Tokens") <> vbYes Then
        Exit Sub
    End If

    ' Revoking a refresh token invalidates its access tokens too
    sTokenToRevoke = Trim$(LoadToken("GOOGLE_REFRESH_TOKEN"))
    If Len(sTokenToRevoke) = 0 Then
        sTokenToRevoke = Trim$(LoadToken("GOOGLE_USER_TOKEN"))
    End If

    Screen.MousePointer = vbHourglass
    If Len(sTokenToRevoke) > 0 Then
        bOk = RevokeToken(sTokenToRevoke)
    Else
        bOk = True
    End If

    ClearSavedTokens
    GOOGLE_USER_TOKEN.Text = vbNullString
    GOOGLE_REFRESH_TOKEN.Text = vbNullString
    UpdateStatus
    Screen.MousePointer = vbDefault

    If bOk Then
        MsgBox "Tokens revoked and cleared.", vbInformation
    Else
        MsgBox "Local tokens were cleared, but Google revoke returned an error:" & vbCrLf & LastError, vbExclamation
    End If
End Sub

Private Sub cmdSendEmail_Click()
    SaveFormFields
    frmEmail.Show , Me
End Sub

Private Sub Form_Load()
    Dim ctlGeneric As Control
    Dim sClientId As String
    Dim sClientSecret As String
    Dim sRedirectUri As String

    m_CollapsedWidth = Me.Width
    Randomize Timer

    ' Restore saved fields from the registry (sensitive fields are decrypted on load)
    For Each ctlGeneric In Me.Controls
        If TypeOf ctlGeneric Is TextBox Then
            If ctlGeneric.Name <> "txtDebug" Then
                ctlGeneric.Text = LoadToken(ctlGeneric.Name, ctlGeneric.Text)
            End If
        End If
    Next

    ' Auto-import env.json on first run when no Client ID is saved yet
    If Len(Trim$(GOOGLE_CLIENT_ID.Text)) = 0 Then
        If Dir$(App.path & "\env.json") = vbNullString Then
            MsgBox "Missing env.json. Please see README.txt (and env.example.json) for setup instructions.", vbCritical
            End
        End If

        If Not LoadEnvJson(App.path & "\env.json", sClientId, sClientSecret, sRedirectUri, GOOGLE_OAUTH_ENDPOINT, GOOGLE_TOKEN_ENDPOINT) Then
            MsgBox LastError, vbCritical
            End
        End If

        GOOGLE_CLIENT_ID.Text = sClientId
        GOOGLE_CLIENT_SECRET.Text = sClientSecret
        If Len(sRedirectUri) > 0 Then
            GOOGLE_REDIRECT_URI.Text = sRedirectUri
        End If

        SaveFormFields
    Else
        GOOGLE_OAUTH_ENDPOINT = LoadToken("GOOGLE_OAUTH_ENDPOINT", "https://accounts.google.com/o/oauth2/auth")
        GOOGLE_TOKEN_ENDPOINT = LoadToken("GOOGLE_TOKEN_ENDPOINT", "https://oauth2.googleapis.com/token")
        SaveToken "GOOGLE_OAUTH_ENDPOINT", GOOGLE_OAUTH_ENDPOINT
        SaveToken "GOOGLE_TOKEN_ENDPOINT", GOOGLE_TOKEN_ENDPOINT
    End If

    ApplySecretMask
    Call LoadTokenExpiry

    ' If we have a refresh token and the access token is missing or expired, refresh on startup
    If Len(Trim$(GOOGLE_REFRESH_TOKEN.Text)) > 0 Then
        If IsTokenExpired() Or Len(Trim$(GOOGLE_USER_TOKEN.Text)) = 0 Then
            If RefreshToken() Then
                GOOGLE_USER_TOKEN.Text = LoadToken("GOOGLE_USER_TOKEN")
            End If
        End If
    End If

    UpdateStatus
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Dim frmTest As Form

    SaveFormFields

    For Each frmTest In Forms
        If Not (frmTest Is Me) Then
            Unload frmTest
            Set frmTest = Nothing
        End If
    Next
End Sub

Private Sub SaveFormFields()
    Dim ctlGeneric As Control

    For Each ctlGeneric In Me.Controls
        If TypeOf ctlGeneric Is TextBox Then
            If ctlGeneric.Name <> "txtDebug" Then
                SaveToken ctlGeneric.Name, ctlGeneric.Text
            End If
        End If
    Next

    SaveToken "GOOGLE_OAUTH_ENDPOINT", GOOGLE_OAUTH_ENDPOINT
    SaveToken "GOOGLE_TOKEN_ENDPOINT", GOOGLE_TOKEN_ENDPOINT
End Sub

Public Sub UpdateStatus()
    Dim bHasAccess As Boolean
    Dim bHasRefresh As Boolean

    bHasAccess = (Len(Trim$(GOOGLE_USER_TOKEN.Text)) > 0)
    bHasRefresh = (Len(Trim$(GOOGLE_REFRESH_TOKEN.Text)) > 0)

    If Not bHasAccess Then
        If bHasRefresh Then
            lblStatus.Caption = "Status: No access token (refresh token available)"
            lblStatus.ForeColor = &H4080&
        Else
            lblStatus.Caption = "Status: Not authorized"
            lblStatus.ForeColor = &H808080
        End If
    Else
        If TokenExpiresAt = 0 Then Call LoadTokenExpiry
        If IsTokenExpired() Then
            If bHasRefresh Then
                lblStatus.Caption = "Status: Access token expired (refresh available)"
            Else
                lblStatus.Caption = "Status: Access token expired"
            End If
            lblStatus.ForeColor = &H4080&
        ElseIf TokenExpiresAt > 0 Then
            lblStatus.Caption = "Status: Authorized (expires " & Format$(TokenExpiresAt, "h:nn AM/PM") & ")"
            lblStatus.ForeColor = &H8000&
        Else
            lblStatus.Caption = "Status: Authorized"
            lblStatus.ForeColor = &H8000&
        End If
    End If
End Sub

' Callback from frmWebServer when authorization code is received
Public Sub OAuthTokenRecieved(ByVal strOAuthToken As String)
    SaveToken "GOOGLE_OAUTH_TOKEN", strOAuthToken
    SaveFormFields

    Screen.MousePointer = vbHourglass
    If RequestToken(strOAuthToken) Then
        GOOGLE_USER_TOKEN.Text = LoadToken("GOOGLE_USER_TOKEN")
        GOOGLE_REFRESH_TOKEN.Text = LoadToken("GOOGLE_REFRESH_TOKEN")
        UpdateStatus
        Screen.MousePointer = vbDefault
    Else
        UpdateStatus
        Screen.MousePointer = vbDefault
        MsgBox "Error retrieving User token!" & vbCrLf & LastError, vbCritical
    End If
End Sub

' Callback from frmWebServer when an authorization error occurs
Public Sub OAuthError(ByVal ErrCode As String, ByVal ErrDescription As String)
    MsgBox ErrCode & " - " & ErrDescription, vbCritical
End Sub

Public Sub DebugLog(ByVal strDebug As String)
    With txtDebug
        .Text = .Text & strDebug & vbCrLf
        .SelStart = Len(.Text)
    End With
End Sub
