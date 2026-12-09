Attribute VB_Name = "modGoogle"
Option Explicit

Public DEBUG_MODE As Boolean

Public GOOGLE_OAUTH_ENDPOINT As String
Public GOOGLE_TOKEN_ENDPOINT As String

Public LastError As String
Public TokenExpiresAt As Date

Private m_CodeVerifier As String
Private m_OAuthState As String

Private Const REG_APP As String = "Google Oauth 2.0"
Private Const REG_SEC As String = "Tokens"

Private Const DEFAULT_OAUTH_ENDPOINT As String = "https://accounts.google.com/o/oauth2/auth"
Private Const DEFAULT_TOKEN_ENDPOINT As String = "https://oauth2.googleapis.com/token"
Private Const DEFAULT_REVOKE_ENDPOINT As String = "https://oauth2.googleapis.com/revoke"

' Keys encrypted at rest via Windows DPAPI
Private Function IsSensitiveKey(ByVal strTokenName As String) As Boolean
    Select Case strTokenName
        Case "GOOGLE_CLIENT_SECRET", "GOOGLE_USER_TOKEN", "GOOGLE_REFRESH_TOKEN", "GOOGLE_OAUTH_TOKEN"
            IsSensitiveKey = True
    End Select
End Function

Sub SaveToken(ByVal strTokenName As String, ByVal strTokenValue As String)
    Dim sToStore As String

    If IsSensitiveKey(strTokenName) And Len(strTokenValue) > 0 Then
        sToStore = ProtectString(strTokenValue)
    Else
        sToStore = strTokenValue
    End If

    SaveSetting REG_APP, REG_SEC, strTokenName, sToStore
End Sub

Function LoadToken(ByVal strTokenName As String, Optional ByVal strDefault As String) As String
    Dim sStored As String

    sStored = GetSetting(REG_APP, REG_SEC, strTokenName, vbNullString)
    If Len(sStored) = 0 Then
        LoadToken = strDefault
        Exit Function
    End If

    If IsSensitiveKey(strTokenName) Then
        LoadToken = UnprotectString(sStored)
        ' Fall back to the raw value if older runs saved it unencrypted
        If Len(LoadToken) = 0 And Len(sStored) > 0 And Left$(sStored, 6) <> "DPAPI:" Then
            LoadToken = sStored
        End If
    Else
        LoadToken = sStored
    End If
End Function

Public Sub ClearSavedTokens()
    SaveToken "GOOGLE_USER_TOKEN", vbNullString
    SaveToken "GOOGLE_REFRESH_TOKEN", vbNullString
    SaveToken "GOOGLE_OAUTH_TOKEN", vbNullString
    SaveToken "GOOGLE_TOKEN_EXPIRES", vbNullString
    TokenExpiresAt = 0
    m_CodeVerifier = vbNullString
    m_OAuthState = vbNullString
End Sub

Public Sub SaveTokenExpiry(ByVal lExpiresInSeconds As Long)
    If lExpiresInSeconds > 0 Then
        TokenExpiresAt = DateAdd("s", lExpiresInSeconds, Now)
        SaveToken "GOOGLE_TOKEN_EXPIRES", Trim$(Str$(CDbl(TokenExpiresAt)))
    End If
End Sub

Public Function LoadTokenExpiry() As Date
    Dim sVal As String

    sVal = LoadToken("GOOGLE_TOKEN_EXPIRES", vbNullString)
    If Val(sVal) > 0 Then
        TokenExpiresAt = CDate(Val(sVal))
    Else
        TokenExpiresAt = 0
    End If
    LoadTokenExpiry = TokenExpiresAt
End Function

Public Function IsTokenExpired() As Boolean
    If TokenExpiresAt = 0 Then
        Call LoadTokenExpiry
    End If
    ' Refresh 60 seconds early so a token doesn't expire mid-request
    If TokenExpiresAt > 0 Then
        IsTokenExpired = (DateAdd("s", 60, Now) >= TokenExpiresAt)
    End If
End Function

' Parse Google Cloud Console OAuth JSON (supports both "installed" Desktop and "web" Web App formats)
Public Function LoadEnvJson( _
    ByVal strPath As String, _
    ByRef sClientId As String, _
    ByRef sClientSecret As String, _
    ByRef sRedirectUri As String, _
    ByRef sAuthUri As String, _
    ByRef sTokenUri As String) As Boolean

    Dim parser As JSonFast
    Dim sPrefix As String

    LastError = vbNullString
    If Not FileExist(strPath) Then
        LastError = "Credential file is empty or missing: " & strPath
        Exit Function
    End If

    On Error GoTo ParseErr
    Set parser = New JSonFast
    parser.ParseFile strPath

    If parser.Exists("installed/client_id") Then
        sPrefix = "installed/"
    ElseIf parser.Exists("web/client_id") Then
        sPrefix = "web/"
    Else
        sPrefix = vbNullString
    End If

    If parser.Exists(sPrefix & "client_id") Then sClientId = parser(sPrefix & "client_id")
    If parser.Exists(sPrefix & "client_secret") Then sClientSecret = parser(sPrefix & "client_secret")
    If parser.Exists(sPrefix & "auth_uri") Then sAuthUri = parser(sPrefix & "auth_uri")
    If parser.Exists(sPrefix & "token_uri") Then sTokenUri = parser(sPrefix & "token_uri")

    If parser.Exists(sPrefix & "redirect_uris/0") Then
        sRedirectUri = parser(sPrefix & "redirect_uris/0")
    ElseIf parser.Exists(sPrefix & "redirect_uris") Then
        sRedirectUri = parser(sPrefix & "redirect_uris")
    End If

    ' Google Desktop App credentials default to "http://localhost" without a port
    If LCase$(sRedirectUri) = "http://localhost" Or LCase$(sRedirectUri) = "http://127.0.0.1" Then
        sRedirectUri = sRedirectUri & ":8888"
    End If

    If Len(sAuthUri) = 0 Then sAuthUri = DEFAULT_OAUTH_ENDPOINT
    If Len(sTokenUri) = 0 Then sTokenUri = DEFAULT_TOKEN_ENDPOINT

    LoadEnvJson = (Len(sClientId) > 0)
    If Not LoadEnvJson Then
        LastError = "client_id was not found in " & strPath
    End If
    Exit Function

ParseErr:
    LastError = "Failed to parse JSON in " & strPath & ": " & Err.Description
    LoadEnvJson = False
End Function

' Build the OAuth 2.0 authorization URL with PKCE (S256) and CSRF state nonce
Public Function BuildAuthUrl(ByVal sClientId As String, ByVal sRedirectUri As String, ByVal sScopes As String) As String
    Dim sEndpoint As String
    Dim sChallenge As String
    Dim sQuery As String

    sEndpoint = GOOGLE_OAUTH_ENDPOINT
    If Len(sEndpoint) = 0 Then sEndpoint = DEFAULT_OAUTH_ENDPOINT

    m_CodeVerifier = GeneratePkceVerifier()
    sChallenge = ComputePkceChallenge(m_CodeVerifier)
    m_OAuthState = GenerateStateNonce()

    ' prompt=consent makes Google return a refresh_token even if the user already approved the app before
    sQuery = "access_type=offline" & _
             "&prompt=consent" & _
             "&response_type=code" & _
             "&include_granted_scopes=true" & _
             "&client_id=" & URLEncode_UTF8(Trim$(sClientId), False) & _
             "&redirect_uri=" & URLEncode_UTF8(Trim$(sRedirectUri), False) & _
             "&scope=" & URLEncode_UTF8(Trim$(sScopes), False) & _
             "&state=" & URLEncode_UTF8(m_OAuthState, False) & _
             "&code_challenge=" & URLEncode_UTF8(sChallenge, False) & _
             "&code_challenge_method=S256"

    BuildAuthUrl = sEndpoint & "?" & sQuery
End Function

' Verify the OAuth callback state against the nonce generated for the active request
Public Function ValidateOAuthState(ByVal sState As String) As Boolean
    ValidateOAuthState = (Len(m_OAuthState) > 0 And sState = m_OAuthState)
End Function

' Exchange authorization code for access and refresh tokens
Public Function RequestToken(ByVal strOAuthCode As String) As Boolean
    Dim sEndpoint As String
    Dim sClientId As String
    Dim sClientSecret As String
    Dim sRedirectUri As String
    Dim sReq As String
    Dim sBuff As String
    Dim lStatus As Long
    Dim parser As JSonFast

    LastError = vbNullString
    sEndpoint = GOOGLE_TOKEN_ENDPOINT
    If Len(sEndpoint) = 0 Then sEndpoint = DEFAULT_TOKEN_ENDPOINT

    sClientId = Trim$(LoadToken("GOOGLE_CLIENT_ID"))
    sClientSecret = Trim$(LoadToken("GOOGLE_CLIENT_SECRET"))
    sRedirectUri = Trim$(LoadToken("GOOGLE_REDIRECT_URI"))

    sReq = "code=" & URLEncode_UTF8(strOAuthCode, False) & _
           "&client_id=" & URLEncode_UTF8(sClientId, False) & _
           "&client_secret=" & URLEncode_UTF8(sClientSecret, False) & _
           "&redirect_uri=" & URLEncode_UTF8(sRedirectUri, False) & _
           "&grant_type=authorization_code"

    If Len(m_CodeVerifier) > 0 Then
        sReq = sReq & "&code_verifier=" & URLEncode_UTF8(m_CodeVerifier, False)
    End If

    On Error GoTo HttpErr
    With New WinHttp.WinHttpRequest
        .SetTimeouts 10000, 10000, 15000, 30000
        .Open "POST", sEndpoint, False
        .SetRequestHeader "Content-Type", "application/x-www-form-urlencoded"
        .SetRequestHeader "Accept", "application/json"
        .Send sReq
        lStatus = .Status
        sBuff = .ResponseText
    End With
    On Error GoTo 0

    If DEBUG_MODE Then frmGoogle.DebugLog "Token Exchange HTTP " & CStr(lStatus) & ":" & vbCrLf & sBuff

    If InStr(1, sBuff, "<!DOCTYPE", vbTextCompare) > 0 Or InStr(1, sBuff, "<html", vbTextCompare) > 0 Then
        LastError = "Token endpoint returned HTML instead of JSON (HTTP " & CStr(lStatus) & ")."
        Exit Function
    End If

    On Error GoTo JsonErr
    Set parser = New JSonFast
    parser.Parse sBuff
    On Error GoTo 0

    If parser.Exists("error") Then
        LastError = parser("error")
        If parser.Exists("error_description") Then
            LastError = LastError & ": " & parser("error_description")
        End If
        Exit Function
    End If

    If parser.Exists("access_token") Then
        SaveToken "GOOGLE_USER_TOKEN", parser("access_token")
    Else
        LastError = "Token response did not include an access_token."
        Exit Function
    End If

    ' Google only sends refresh_token on initial consent (or prompt=consent), so keep any existing one
    If parser.Exists("refresh_token") Then
        If Len(parser("refresh_token")) > 0 Then
            SaveToken "GOOGLE_REFRESH_TOKEN", parser("refresh_token")
        End If
    End If

    If parser.Exists("expires_in") Then
        Call SaveTokenExpiry(parser.ItemAsLong("expires_in"))
    End If

    m_CodeVerifier = vbNullString
    m_OAuthState = vbNullString
    RequestToken = True
    Exit Function

HttpErr:
    LastError = "HTTP error requesting token: " & Err.Description
    Exit Function

JsonErr:
    LastError = "Invalid JSON from token endpoint: " & Err.Description
End Function

' Request a new access token using the stored refresh token
Public Function RefreshToken() As Boolean
    Dim sEndpoint As String
    Dim sRefreshToken As String
    Dim sClientId As String
    Dim sClientSecret As String
    Dim sReq As String
    Dim sBuff As String
    Dim lStatus As Long
    Dim parser As JSonFast

    LastError = vbNullString
    sEndpoint = GOOGLE_TOKEN_ENDPOINT
    If Len(sEndpoint) = 0 Then sEndpoint = DEFAULT_TOKEN_ENDPOINT

    sRefreshToken = Trim$(LoadToken("GOOGLE_REFRESH_TOKEN"))
    If Len(sRefreshToken) = 0 Then
        LastError = "No refresh token is stored."
        Exit Function
    End If

    sClientId = Trim$(LoadToken("GOOGLE_CLIENT_ID"))
    sClientSecret = Trim$(LoadToken("GOOGLE_CLIENT_SECRET"))

    sReq = "refresh_token=" & URLEncode_UTF8(sRefreshToken, False) & _
           "&client_id=" & URLEncode_UTF8(sClientId, False) & _
           "&client_secret=" & URLEncode_UTF8(sClientSecret, False) & _
           "&grant_type=refresh_token"

    On Error GoTo HttpErr
    With New WinHttp.WinHttpRequest
        .SetTimeouts 10000, 10000, 15000, 30000
        .Open "POST", sEndpoint, False
        .SetRequestHeader "Content-Type", "application/x-www-form-urlencoded"
        .SetRequestHeader "Accept", "application/json"
        .Send sReq
        lStatus = .Status
        sBuff = .ResponseText
    End With
    On Error GoTo 0

    If DEBUG_MODE Then frmGoogle.DebugLog "Token Refresh HTTP " & CStr(lStatus) & ":" & vbCrLf & sBuff

    On Error GoTo JsonErr
    Set parser = New JSonFast
    parser.Parse sBuff
    On Error GoTo 0

    If parser.Exists("error") Then
        LastError = parser("error")
        If parser.Exists("error_description") Then
            LastError = LastError & ": " & parser("error_description")
        End If
        Exit Function
    End If

    If parser.Exists("access_token") Then
        SaveToken "GOOGLE_USER_TOKEN", parser("access_token")
        If parser.Exists("expires_in") Then
            Call SaveTokenExpiry(parser.ItemAsLong("expires_in"))
        End If
        RefreshToken = True
    Else
        LastError = "Refresh response did not include an access_token."
    End If
    Exit Function

HttpErr:
    LastError = "HTTP error refreshing token: " & Err.Description
    Exit Function

JsonErr:
    LastError = "Invalid JSON from refresh endpoint: " & Err.Description
End Function

' Revoke an access or refresh token via POST body
Public Function RevokeToken(ByVal strToken As String) As Boolean
    Dim sBody As String
    Dim lStatus As Long

    LastError = vbNullString
    If Len(Trim$(strToken)) = 0 Then
        RevokeToken = True
        Exit Function
    End If

    sBody = "token=" & URLEncode_UTF8(Trim$(strToken), False)

    On Error GoTo HttpErr
    With New WinHttp.WinHttpRequest
        .SetTimeouts 10000, 10000, 15000, 30000
        .Open "POST", DEFAULT_REVOKE_ENDPOINT, False
        .SetRequestHeader "Content-Type", "application/x-www-form-urlencoded"
        .Send sBody
        lStatus = .Status
        RevokeToken = (lStatus = 200)
        If Not RevokeToken Then
            LastError = "Revoke failed (HTTP " & CStr(lStatus) & "): " & .ResponseText
        End If
    End With
    Exit Function

HttpErr:
    LastError = "HTTP error revoking token: " & Err.Description
    RevokeToken = False
End Function

' Get the email address of the authenticated Gmail user (requires gmail.readonly or gmail.metadata scope)
Public Function GetGmail(ByVal UserID As String) As String
    Dim sBuff As String
    Dim lStatus As Long
    Dim parser As JSonFast

    LastError = vbNullString
    On Error GoTo HttpErr
    With New WinHttp.WinHttpRequest
        .SetTimeouts 10000, 10000, 15000, 30000
        .Open "GET", "https://gmail.googleapis.com/gmail/v1/users/" & URLEncode_UTF8(UserID, False) & "/profile", False
        .SetRequestHeader "Authorization", "Bearer " & LoadToken("GOOGLE_USER_TOKEN")
        .SetRequestHeader "Accept", "application/json"
        .Send
        lStatus = .Status
        sBuff = .ResponseText
    End With
    On Error GoTo 0

    If DEBUG_MODE Then frmGoogle.DebugLog "Profile HTTP " & CStr(lStatus) & ":" & vbCrLf & sBuff

    On Error GoTo JsonErr
    Set parser = New JSonFast
    parser.Parse sBuff
    On Error GoTo 0

    If lStatus = 200 And parser.Exists("emailAddress") Then
        GetGmail = parser("emailAddress")
    End If
    Exit Function

HttpErr:
    LastError = "HTTP error querying profile: " & Err.Description
    Exit Function

JsonErr:
    LastError = "Invalid JSON from Gmail profile endpoint: " & Err.Description
End Function

' Encode non-ASCII header text per RFC 2047 UTF-8 Base64
Private Function EncodeRfc2047Header(ByVal sValue As String) As String
    Dim i As Long
    Dim ch As Integer
    Dim bNeedsEncode As Boolean
    Dim baUtf8() As Byte

    sValue = SanitizeHeaderValue(sValue)
    For i = 1 To Len(sValue)
        ch = AscW(Mid$(sValue, i, 1))
        If ch < 32 Or ch > 126 Then
            bNeedsEncode = True
            Exit For
        End If
    Next i

    If bNeedsEncode Then
        baUtf8 = StringToUtf8Bytes(sValue)
        EncodeRfc2047Header = "=?UTF-8?B?" & EncBase64(baUtf8) & "?="
    Else
        EncodeRfc2047Header = sValue
    End If
End Function

' Strip CR/LF so user input cannot inject extra email headers
Private Function SanitizeHeaderValue(ByVal sValue As String) As String
    sValue = Replace$(sValue, vbCr, " ")
    sValue = Replace$(sValue, vbLf, " ")
    SanitizeHeaderValue = Trim$(sValue)
End Function

' Create a Base64URL-encoded JSON payload {"raw":"..."} for Gmail API messages.send
Function CreateGmail( _
    ByVal eAddress As String, _
    ByVal eSubject As String, _
    ByVal eMessage As String, _
    Optional ByVal eCC As String = vbNullString, _
    Optional ByVal IsHtml As Boolean = False, _
    Optional ByVal Attachments As Collection = Nothing) As String

    Dim strHeaders As String
    Dim strBodyType As String
    Dim strBoundary As String
    Dim strMime As String
    Dim baBody() As Byte
    Dim baFile() As Byte
    Dim baMime() As Byte
    Dim vItem As Variant
    Dim sFilePath As String
    Dim sFileName As String
    Dim sMimeType As String
    Dim lSlash As Long
    Dim sRaw As String
    Dim writer As JSonWrite

    If IsHtml Then
        strBodyType = "text/html"
    Else
        strBodyType = "text/plain"
    End If

    strHeaders = "MIME-Version: 1.0" & vbCrLf & _
                 "Date: " & GetRfc2822Date() & vbCrLf & _
                 "To: " & SanitizeHeaderValue(eAddress) & vbCrLf

    If Len(Trim$(eCC)) > 0 Then
        strHeaders = strHeaders & "Cc: " & SanitizeHeaderValue(eCC) & vbCrLf
    End If

    strHeaders = strHeaders & "Subject: " & EncodeRfc2047Header(eSubject) & vbCrLf

    baBody = StringToUtf8Bytes(eMessage)

    Dim bHasAttachments As Boolean
    If Not Attachments Is Nothing Then
        bHasAttachments = (Attachments.Count > 0)
    End If

    If Not bHasAttachments Then
        strMime = strHeaders & _
                  "Content-Type: " & strBodyType & "; charset=""utf-8""" & vbCrLf & _
                  "Content-Transfer-Encoding: base64" & vbCrLf & vbCrLf & _
                  WrapBase64(EncBase64(baBody), 76) & vbCrLf
    Else
        strBoundary = "----=_Part_" & GenerateRandomString(18)
        strMime = strHeaders & _
                  "Content-Type: multipart/mixed; boundary=""" & strBoundary & """" & vbCrLf & vbCrLf & _
                  "--" & strBoundary & vbCrLf & _
                  "Content-Type: " & strBodyType & "; charset=""utf-8""" & vbCrLf & _
                  "Content-Transfer-Encoding: base64" & vbCrLf & vbCrLf & _
                  WrapBase64(EncBase64(baBody), 76) & vbCrLf

        For Each vItem In Attachments
            sFilePath = CStr(vItem)
            If FileExist(sFilePath) Then
                baFile = FileToBytes(sFilePath)
                lSlash = InStrRev(sFilePath, "\")
                If lSlash > 0 Then
                    sFileName = Mid$(sFilePath, lSlash + 1)
                Else
                    sFileName = sFilePath
                End If
                sFileName = Replace$(SanitizeHeaderValue(sFileName), """", "'")
                sMimeType = GetMimeType(sFileName)

                strMime = strMime & _
                          "--" & strBoundary & vbCrLf & _
                          "Content-Type: " & sMimeType & "; name=""" & sFileName & """" & vbCrLf & _
                          "Content-Disposition: attachment; filename=""" & sFileName & """" & vbCrLf & _
                          "Content-Transfer-Encoding: base64" & vbCrLf & vbCrLf & _
                          WrapBase64(EncBase64(baFile), 76) & vbCrLf
            End If
        Next vItem

        strMime = strMime & "--" & strBoundary & "--" & vbCrLf
    End If

    If DEBUG_MODE Then frmGoogle.DebugLog strMime

    ' Gmail expects the whole MIME message encoded as URL-safe Base64 without '=' padding
    baMime = StringToUtf8Bytes(strMime)
    sRaw = EncBase64Url(baMime, True)
    Set writer = New JSonWrite
    writer.BeginObject
    writer.AddString "raw", sRaw
    writer.EndObject
    CreateGmail = writer.ToString()
End Function

' Send a raw JSON message payload via Gmail API, refreshing expired access tokens automatically
Function SendGmail(ByVal strEmailAddr As String, ByVal strRawMessage As String, Optional ByVal bIsRetry As Boolean = False) As Boolean
    Dim sToken As String
    Dim sBuff As String
    Dim lStatus As Long
    Dim parser As JSonFast
    Dim bIs401 As Boolean

    LastError = vbNullString

    ' Refresh ahead of time if we know the access token is expired
    If Not bIsRetry And IsTokenExpired() Then
        If Len(LoadToken("GOOGLE_REFRESH_TOKEN")) > 0 Then
            Call RefreshToken
        End If
    End If

    sToken = LoadToken("GOOGLE_USER_TOKEN")
    If Len(sToken) = 0 Then
        LastError = "No access token found. Please authorize with Google first."
        Exit Function
    End If

    On Error GoTo HttpErr
    With New WinHttp.WinHttpRequest
        .SetTimeouts 10000, 10000, 15000, 30000
        .Open "POST", "https://gmail.googleapis.com/gmail/v1/users/" & URLEncode_UTF8(strEmailAddr, False) & "/messages/send", False
        .SetRequestHeader "Authorization", "Bearer " & sToken
        .SetRequestHeader "Content-Type", "application/json"
        .SetRequestHeader "Accept", "application/json"
        .Send strRawMessage
        lStatus = .Status
        sBuff = .ResponseText
    End With
    On Error GoTo 0

    If DEBUG_MODE Then frmGoogle.DebugLog "SendGmail HTTP " & CStr(lStatus) & ":" & vbCrLf & sBuff

    bIs401 = (lStatus = 401)

    On Error Resume Next
    Set parser = New JSonFast
    parser.Parse sBuff
    If Err.Number = 0 Then
        If parser.Exists("error/code") Then
            If parser.ItemAsLong("error/code") = 401 Then bIs401 = True
        End If
        If parser.Exists("error/message") Then
            LastError = "HTTP " & CStr(lStatus) & ": " & parser("error/message")
        End If
    End If
    Err.Clear
    On Error GoTo 0

    ' Retry once with a fresh token on HTTP 401
    If bIs401 And Not bIsRetry Then
        If RefreshToken() Then
            SendGmail = SendGmail(strEmailAddr, strRawMessage, True)
            Exit Function
        End If
    End If

    If lStatus = 200 Then
        LastError = vbNullString
        SendGmail = True
    Else
        If Len(LastError) = 0 Then
            LastError = "Send failed (HTTP " & CStr(lStatus) & "): " & sBuff
        End If
        SendGmail = False
    End If
    Exit Function

HttpErr:
    LastError = "HTTP error sending email: " & Err.Description
    SendGmail = False
End Function
