Attribute VB_Name = "modHelper"
Option Explicit

' General helpers: browser launch, UTF-8/Base64/URL encoding, RFC 2822 dates, and file dialogs

Private Const CP_UTF8 As Long = 65001

Private Const TIME_ZONE_ID_STANDARD As Long = 1
Private Const TIME_ZONE_ID_DAYLIGHT As Long = 2

Private Const OFN_HIDEREADONLY As Long = &H4&
Private Const OFN_NOCHANGEDIR As Long = &H8&
Private Const OFN_PATHMUSTEXIST As Long = &H800&
Private Const OFN_FILEMUSTEXIST As Long = &H1000&

Private Type SYSTEMTIME
    wYear As Integer
    wMonth As Integer
    wDayOfWeek As Integer
    wDay As Integer
    wHour As Integer
    wMinute As Integer
    wSecond As Integer
    wMilliseconds As Integer
End Type

Private Type TIME_ZONE_INFORMATION
    Bias As Long
    StandardName(0 To 31) As Integer
    StandardDate As SYSTEMTIME
    StandardBias As Long
    DaylightName(0 To 31) As Integer
    DaylightDate As SYSTEMTIME
    DaylightBias As Long
End Type

Private Type OPENFILENAMEW
    lStructSize As Long
    hwndOwner As Long
    hInstance As Long
    lpstrFilter As Long
    lpstrCustomFilter As Long
    nMaxCustFilter As Long
    nFilterIndex As Long
    lpstrFile As Long
    nMaxFile As Long
    lpstrFileTitle As Long
    nMaxFileTitle As Long
    lpstrInitialDir As Long
    lpstrTitle As Long
    Flags As Long
    nFileOffset As Integer
    nFileExtension As Integer
    lpstrDefExt As Long
    lCustData As Long
    lpfnHook As Long
    lpTemplateName As Long
End Type

Public Declare Function GetActiveWindow Lib "user32" () As Long
Public Declare Function ShellExecuteW Lib "shell32.dll" (ByVal hWnd As Long, ByVal lpOperation As Long, ByVal lpFile As Long, ByVal lpParameters As Long, ByVal lpDirectory As Long, ByVal nShowCmd As Long) As Long

Private Declare Function WideCharToMultiByte Lib "kernel32.dll" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long, ByVal lpMultiByteStr As Long, ByVal cbMultiByte As Long, ByVal lpDefaultChar As Long, ByVal lpUsedDefaultChar As Long) As Long
Private Declare Function MultiByteToWideChar Lib "kernel32.dll" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As Long, ByVal cbMultiByte As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long) As Long
Private Declare Function GetTimeZoneInformation Lib "kernel32.dll" (ByRef lpTimeZoneInformation As TIME_ZONE_INFORMATION) As Long
Private Declare Function GetOpenFileNameW Lib "comdlg32.dll" (ByRef pOpenfilename As OPENFILENAMEW) As Long

Private Const B64_CHAR_DICT As String = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/="

' Open a URL in the user's default browser via ShellExecuteW
Function LaunchDefaultBrowser(ByVal strUrl As String) As Boolean
    Dim lngReturnValue As Long

    strUrl = Trim$(strUrl)
    If Len(strUrl) = 0 Then Exit Function

    lngReturnValue = ShellExecuteW(GetActiveWindow(), ByVal StrPtr("open"), ByVal StrPtr(strUrl), 0&, 0&, 1&)
    If lngReturnValue > 32 Then
        LaunchDefaultBrowser = True
        Exit Function
    End If

    On Error GoTo Exit_This
    Shell "explorer """ & strUrl & """", vbNormalFocus
    LaunchDefaultBrowser = True
Exit_This:
    On Error GoTo 0
End Function

' Convert a VB6 Unicode string to a UTF-8 byte array
Public Function StringToUtf8Bytes(ByVal sText As String) As Byte()
    Dim cbLen As Long
    Dim baOut() As Byte

    If Len(sText) = 0 Then
        StringToUtf8Bytes = vbNullString
        Exit Function
    End If

    cbLen = WideCharToMultiByte(CP_UTF8, 0&, StrPtr(sText), Len(sText), 0&, 0&, 0&, 0&)
    If cbLen > 0 Then
        ReDim baOut(0 To cbLen - 1) As Byte
        Call WideCharToMultiByte(CP_UTF8, 0&, StrPtr(sText), Len(sText), VarPtr(baOut(0)), cbLen, 0&, 0&)
        StringToUtf8Bytes = baOut
    Else
        StringToUtf8Bytes = vbNullString
    End If
End Function

' Convert a UTF-8 byte array to a VB6 Unicode string
Public Function Utf8BytesToString(ByRef baUtf8() As Byte) As String
    Dim lLBound As Long
    Dim lUBound As Long
    Dim cbLen As Long
    Dim cchOut As Long
    Dim sOut As String

    On Error GoTo EmptyArr
    lLBound = LBound(baUtf8)
    lUBound = UBound(baUtf8)
    On Error GoTo 0

    cbLen = lUBound - lLBound + 1
    If cbLen <= 0 Then Exit Function

    cchOut = MultiByteToWideChar(CP_UTF8, 0&, VarPtr(baUtf8(lLBound)), cbLen, 0&, 0&)
    If cchOut > 0 Then
        sOut = Space$(cchOut)
        Call MultiByteToWideChar(CP_UTF8, 0&, VarPtr(baUtf8(lLBound)), cbLen, StrPtr(sOut), cchOut)
        Utf8BytesToString = sOut
    End If
    Exit Function

EmptyArr:
    Utf8BytesToString = vbNullString
End Function

' URL-encode UTF-8 bytes per RFC 3986 (set WeakEncode=True to keep & and = unencoded)
Public Function URLEncode_UTF8(ByVal sText As String, Optional ByVal WeakEncode As Boolean = False) As String
    Dim baUtf8() As Byte
    Dim i As Long
    Dim b As Byte
    Dim FinalPos As Long
    Dim sHex As String

    If Len(sText) = 0 Then Exit Function

    baUtf8 = StringToUtf8Bytes(sText)
    If UBound(baUtf8) < LBound(baUtf8) Then Exit Function

    URLEncode_UTF8 = Space$((UBound(baUtf8) - LBound(baUtf8) + 1) * 3)
    FinalPos = 1

    For i = LBound(baUtf8) To UBound(baUtf8)
        b = baUtf8(i)
        Select Case b
            Case 48 To 57, 65 To 90, 97 To 122, 45, 46, 95, 126
                ' RFC 3986 unreserved: 0-9, A-Z, a-z, -, ., _, ~
                Mid$(URLEncode_UTF8, FinalPos, 1) = Chr$(b)
                FinalPos = FinalPos + 1
            Case 61, 38 ' "=" and "&"
                If WeakEncode Then
                    Mid$(URLEncode_UTF8, FinalPos, 1) = Chr$(b)
                    FinalPos = FinalPos + 1
                Else
                    sHex = "%" & Right$("0" & Hex$(b), 2)
                    Mid$(URLEncode_UTF8, FinalPos, 3) = sHex
                    FinalPos = FinalPos + 3
                End If
            Case 32 ' Space
                If WeakEncode Then
                    Mid$(URLEncode_UTF8, FinalPos, 1) = "+"
                    FinalPos = FinalPos + 1
                Else
                    Mid$(URLEncode_UTF8, FinalPos, 3) = "%20"
                    FinalPos = FinalPos + 3
                End If
            Case Else
                sHex = "%" & Right$("0" & Hex$(b), 2)
                Mid$(URLEncode_UTF8, FinalPos, 3) = sHex
                FinalPos = FinalPos + 3
        End Select
    Next i

    URLEncode_UTF8 = Left$(URLEncode_UTF8, FinalPos - 1)
End Function

' Decode URL-encoded UTF-8 string (including + as space)
Public Function URLDecode(ByVal sText As String) As String
    Dim baOut() As Byte
    Dim lLen As Long
    Dim X As Long
    Dim lPos As Long
    Dim sChar As String
    Dim sHex As String

    lLen = Len(sText)
    If lLen = 0 Then Exit Function

    ReDim baOut(0 To lLen - 1) As Byte
    lPos = 0
    X = 1

    Do While X <= lLen
        sChar = Mid$(sText, X, 1)
        If sChar = "%" And X + 2 <= lLen Then
            sHex = Mid$(sText, X + 1, 2)
            If IsHexPair(sHex) Then
                baOut(lPos) = CByte(Val("&H" & sHex))
                X = X + 3
            Else
                baOut(lPos) = Asc("%")
                X = X + 1
            End If
        ElseIf sChar = "+" Then
            baOut(lPos) = 32
            X = X + 1
        Else
            baOut(lPos) = CByte(AscW(sChar) And &HFF&)
            X = X + 1
        End If
        lPos = lPos + 1
    Loop

    If lPos > 0 Then
        ReDim Preserve baOut(0 To lPos - 1) As Byte
        URLDecode = Utf8BytesToString(baOut)
    End If
End Function

Private Function IsHexPair(ByVal sHex As String) As Boolean
    Dim i As Long
    Dim ch As Integer

    If Len(sHex) <> 2 Then Exit Function
    For i = 1 To 2
        ch = AscW(Mid$(sHex, i, 1))
        Select Case ch
            Case 48 To 57, 65 To 70, 97 To 102
            Case Else
                Exit Function
        End Select
    Next i
    IsHexPair = True
End Function

' Standard Base64 encoding
Function EncBase64(ByteArr() As Byte) As String
    Dim ByteBuf() As Byte
    Dim ByteLen As Long
    Dim ModVal As Long
    Dim lBase As Long
    Dim lCount As Long
    Dim I As Long
    Dim X As Long

    On Error GoTo B64_ERROR
    lBase = LBound(ByteArr)
    lCount = UBound(ByteArr) - lBase + 1
    If lCount <= 0 Then Exit Function

    ModVal = lCount Mod 3
    ByteLen = lCount - ModVal

    If ModVal <> 0 Then
        ReDim ByteBuf((ByteLen \ 3) * 4 + 3) As Byte
    Else
        ReDim ByteBuf((ByteLen \ 3) * 4 - 1) As Byte
    End If

    For I = 0 To ByteLen - 1 Step 3
        ByteBuf((I \ 3) * 4) = (ByteArr(lBase + I) And &HFC) \ &H4
        ByteBuf((I \ 3) * 4 + 1) = (ByteArr(lBase + I) And &H3) * &H10 + (ByteArr(lBase + I + 1) And &HF0) \ &H10
        ByteBuf((I \ 3) * 4 + 2) = (ByteArr(lBase + I + 1) And &HF) * &H4 + (ByteArr(lBase + I + 2) And &HC0) \ &H40
        ByteBuf((I \ 3) * 4 + 3) = ByteArr(lBase + I + 2) And &H3F
    Next

    If ModVal = 1 Then
        ByteBuf((ByteLen \ 3) * 4) = (ByteArr(lBase + ByteLen) And &HFC) \ &H4
        ByteBuf((ByteLen \ 3) * 4 + 1) = (ByteArr(lBase + ByteLen) And &H3) * &H10
        ByteBuf((ByteLen \ 3) * 4 + 2) = 64
        ByteBuf((ByteLen \ 3) * 4 + 3) = 64
    ElseIf ModVal = 2 Then
        ByteBuf((ByteLen \ 3) * 4) = (ByteArr(lBase + ByteLen) And &HFC) \ &H4
        ByteBuf((ByteLen \ 3) * 4 + 1) = (ByteArr(lBase + ByteLen) And &H3) * &H10 + (ByteArr(lBase + ByteLen + 1) And &HF0) \ &H10
        ByteBuf((ByteLen \ 3) * 4 + 2) = (ByteArr(lBase + ByteLen + 1) And &HF) * &H4
        ByteBuf((ByteLen \ 3) * 4 + 3) = 64
    End If

    ByteLen = UBound(ByteBuf) + 1
    EncBase64 = Space$(ByteLen)
    X = 1
    For I = 0 To ByteLen - 1
        Mid$(EncBase64, X, 1) = Mid$(B64_CHAR_DICT, ByteBuf(I) + 1, 1)
        X = X + 1
    Next

B64_ERROR:
    On Error GoTo 0
End Function

' URL-safe Base64 replaces + with - and / with _ (Gmail API expects unpadded URL-safe Base64)
Public Function EncBase64Url(ByRef ByteArr() As Byte, Optional ByVal OmitPadding As Boolean = True) As String
    Dim sOut As String

    sOut = EncBase64(ByteArr)
    If Len(sOut) = 0 Then Exit Function

    sOut = Replace$(sOut, "+", "-")
    sOut = Replace$(sOut, "/", "_")
    If OmitPadding Then
        Do While Right$(sOut, 1) = "="
            sOut = Left$(sOut, Len(sOut) - 1)
        Loop
    End If

    EncBase64Url = sOut
End Function

' Decode Base64 (accepts standard or URL-safe Base64, ignores whitespace)
Public Function DecBase64(ByVal sBase64 As String) As Byte()
    Dim baClean() As Byte
    Dim baOut() As Byte
    Dim lLen As Long
    Dim lClean As Long
    Dim lOut As Long
    Dim i As Long
    Dim ch As Integer
    Dim v As Long
    Dim v0 As Long, v1 As Long, v2 As Long, v3 As Long
    Dim bPad2 As Boolean, bPad3 As Boolean

    lLen = Len(sBase64)
    If lLen = 0 Then
        DecBase64 = vbNullString
        Exit Function
    End If

    ReDim baClean(0 To lLen - 1) As Byte
    lClean = 0

    For i = 1 To lLen
        ch = AscW(Mid$(sBase64, i, 1))
        Select Case ch
            Case 65 To 90: v = ch - 65          ' A-Z
            Case 97 To 122: v = ch - 71         ' a-z
            Case 48 To 57: v = ch + 4           ' 0-9
            Case 43, 45: v = 62                 ' + or -
            Case 47, 95: v = 63                 ' / or _
            Case 61: v = 64                     ' =
            Case Else: v = -1                   ' ignore whitespace/invalid
        End Select
        If v >= 0 Then
            baClean(lClean) = CByte(v)
            lClean = lClean + 1
        End If
    Next i

    If lClean = 0 Then
        DecBase64 = vbNullString
        Exit Function
    End If

    ' Pad if URL-safe input omitted '='
    Do While (lClean Mod 4) <> 0
        ReDim Preserve baClean(0 To lClean) As Byte
        baClean(lClean) = 64
        lClean = lClean + 1
    Loop

    ReDim baOut(0 To ((lClean \ 4) * 3) - 1) As Byte
    lOut = 0

    For i = 0 To lClean - 1 Step 4
        v0 = baClean(i)
        v1 = baClean(i + 1)
        v2 = baClean(i + 2)
        v3 = baClean(i + 3)

        If v0 = 64 Or v1 = 64 Then Exit For

        bPad2 = (v2 = 64)
        bPad3 = (v3 = 64)
        If bPad2 Then v2 = 0
        If bPad3 Then v3 = 0

        baOut(lOut) = CByte((v0 * 4) Or (v1 \ 16))
        lOut = lOut + 1
        If Not bPad2 Then
            baOut(lOut) = CByte(((v1 And &HF&) * 16) Or (v2 \ 4))
            lOut = lOut + 1
            If Not bPad3 Then
                baOut(lOut) = CByte(((v2 And &H3&) * 64) Or v3)
                lOut = lOut + 1
            End If
        End If
    Next i

    If lOut > 0 Then
        ReDim Preserve baOut(0 To lOut - 1) As Byte
        DecBase64 = baOut
    Else
        DecBase64 = vbNullString
    End If
End Function

' Wrap a Base64 string into CRLF-delimited lines for MIME parts
Public Function WrapBase64(ByVal sB64 As String, Optional ByVal LineLen As Long = 76) As String
    Dim lLen As Long
    Dim lCount As Long
    Dim sLines() As String
    Dim i As Long
    Dim lPos As Long

    lLen = Len(sB64)
    If lLen = 0 Then Exit Function
    If LineLen <= 0 Or lLen <= LineLen Then
        WrapBase64 = sB64
        Exit Function
    End If

    lCount = (lLen + LineLen - 1) \ LineLen
    ReDim sLines(0 To lCount - 1) As String
    lPos = 1
    For i = 0 To lCount - 1
        sLines(i) = Mid$(sB64, lPos, LineLen)
        lPos = lPos + LineLen
    Next i

    WrapBase64 = Join(sLines, vbCrLf)
End Function

' Build an RFC 2822 Date header with the real local UTC offset.
' Uses hardcoded English day/month names so non-English Windows locales still produce valid email headers.
Public Function GetRfc2822Date() As String
    Dim tzi As TIME_ZONE_INFORMATION
    Dim lState As Long
    Dim lBias As Long
    Dim lOffsetMin As Long
    Dim sSign As String
    Dim lHours As Long
    Dim lMins As Long
    Dim dtNow As Date
    Dim vDays As Variant
    Dim vMonths As Variant

    dtNow = Now
    lState = GetTimeZoneInformation(tzi)
    Select Case lState
        Case TIME_ZONE_ID_DAYLIGHT
            lBias = tzi.Bias + tzi.DaylightBias
        Case TIME_ZONE_ID_STANDARD
            lBias = tzi.Bias + tzi.StandardBias
        Case Else
            lBias = tzi.Bias
    End Select

    ' Windows Bias is (UTC - Local), so flip the sign for RFC 2822 (Local - UTC)
    lOffsetMin = -lBias
    If lOffsetMin >= 0 Then
        sSign = "+"
    Else
        sSign = "-"
        lOffsetMin = -lOffsetMin
    End If
    lHours = lOffsetMin \ 60
    lMins = lOffsetMin Mod 60

    vDays = Array("Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat")
    vMonths = Array("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")

    GetRfc2822Date = vDays(Weekday(dtNow, vbSunday) - 1) & ", " & _
                     CStr(Day(dtNow)) & " " & _
                     vMonths(Month(dtNow) - 1) & " " & _
                     CStr(Year(dtNow)) & " " & _
                     Right$("0" & CStr(Hour(dtNow)), 2) & ":" & _
                     Right$("0" & CStr(Minute(dtNow)), 2) & ":" & _
                     Right$("0" & CStr(Second(dtNow)), 2) & " " & _
                     sSign & Right$("0" & CStr(lHours), 2) & Right$("0" & CStr(lMins), 2)
End Function

' Open the Windows file picker via Win32 API so we don't need MSCOMDLG32.OCX
Public Function BrowseForFile(ByVal hWndOwner As Long, Optional ByVal sTitle As String = "Select Attachment") As String
    Dim ofn As OPENFILENAMEW
    Dim sFilter As String
    Dim sFile As String
    Dim lNullPos As Long

    sFilter = "All Files (*.*)" & vbNullChar & "*.*" & vbNullChar & vbNullChar
    sFile = String$(1024, vbNullChar)

    ofn.lStructSize = LenB(ofn)
    ofn.hwndOwner = hWndOwner
    ofn.lpstrFilter = StrPtr(sFilter)
    ofn.nFilterIndex = 1
    ofn.lpstrFile = StrPtr(sFile)
    ofn.nMaxFile = Len(sFile)
    ofn.lpstrTitle = StrPtr(sTitle)
    ofn.Flags = OFN_FILEMUSTEXIST Or OFN_PATHMUSTEXIST Or OFN_NOCHANGEDIR Or OFN_HIDEREADONLY

    If GetOpenFileNameW(ofn) <> 0 Then
        lNullPos = InStr(sFile, vbNullChar)
        If lNullPos > 0 Then
            BrowseForFile = Left$(sFile, lNullPos - 1)
        Else
            BrowseForFile = sFile
        End If
    End If
End Function

' Read a file's raw bytes
Public Function FileToBytes(ByVal strFilePath As String) As Byte()
    Dim intFileNum As Integer
    Dim lSize As Long
    Dim baData() As Byte

    On Error GoTo NO_FILE
    intFileNum = FreeFile
    Open strFilePath For Binary Access Read As #intFileNum
    lSize = LOF(intFileNum)
    If lSize > 0 Then
        ReDim baData(0 To lSize - 1) As Byte
        Get #intFileNum, , baData
        FileToBytes = baData
    Else
        FileToBytes = vbNullString
    End If
    Close #intFileNum
    On Error GoTo 0
    Exit Function

NO_FILE:
    On Error Resume Next
    If intFileNum > 0 Then Close #intFileNum
    On Error GoTo 0
    FileToBytes = vbNullString
End Function

' Map common file extensions to MIME content types
Public Function GetMimeType(ByVal strFileName As String) As String
    Dim lDot As Long
    Dim sExt As String

    lDot = InStrRev(strFileName, ".")
    If lDot > 0 Then
        sExt = LCase$(Mid$(strFileName, lDot))
    End If

    Select Case sExt
        Case ".pdf": GetMimeType = "application/pdf"
        Case ".png": GetMimeType = "image/png"
        Case ".jpg", ".jpeg": GetMimeType = "image/jpeg"
        Case ".gif": GetMimeType = "image/gif"
        Case ".txt", ".log": GetMimeType = "text/plain"
        Case ".csv": GetMimeType = "text/csv"
        Case ".htm", ".html": GetMimeType = "text/html"
        Case ".zip": GetMimeType = "application/zip"
        Case ".json": GetMimeType = "application/json"
        Case ".xml": GetMimeType = "application/xml"
        Case ".doc": GetMimeType = "application/msword"
        Case ".docx": GetMimeType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        Case ".xls": GetMimeType = "application/vnd.ms-excel"
        Case ".xlsx": GetMimeType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        Case Else: GetMimeType = "application/octet-stream"
    End Select
End Function

' Dump a file's contents into a string
Function FileToString(ByVal strFilePath As String) As String
    Dim intFileNum As Integer

    On Error GoTo NO_FILE
    intFileNum = FreeFile
    Open strFilePath For Binary As #intFileNum
    FileToString = Space$(LOF(intFileNum))
    Get #intFileNum, , FileToString
NO_FILE:
    If intFileNum > 0 Then Close #intFileNum
    On Error GoTo 0
End Function

' Check whether a file exists
Function FileExist(ByVal strFilePath As String) As Boolean
    On Error GoTo ErrHandle
    If Not ((GetAttr(strFilePath) And vbDirectory) = vbDirectory) Then
        FileExist = (Dir$(strFilePath) <> vbNullString)
    End If
ErrHandle:
    On Error GoTo 0
End Function

' Generate a random alphanumeric string
Function GenerateRandomString(ByVal nSize As Long) As String
    Dim X As Long

    GenerateRandomString = Space$(nSize)
    For X = 1 To nSize
        Mid$(GenerateRandomString, X, 1) = Mid$(B64_CHAR_DICT, RandomNumber(1, 62), 1)
    Next X
End Function

' Choose a random number in [Minval, Maxval]
Function RandomNumber(Optional ByVal Minval As Long, Optional ByVal Maxval As Long) As Long
    RandomNumber = Int(((Maxval - Minval + 1) * Rnd) + Minval)
    If RandomNumber > Maxval Or RandomNumber < Minval Then
        RandomNumber = Minval
    End If
End Function
