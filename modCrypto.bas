Attribute VB_Name = "modCrypto"
Option Explicit

' Windows security helpers: random bytes, SHA-256, PKCE, state nonce, and DPAPI encryption.
' Uses built-in Windows DLLs (bcrypt, advapi32, crypt32) with no extra references.

Private Type DATA_BLOB
    cbData As Long
    pbData As Long
End Type

Private Const BCRYPT_USE_SYSTEM_PREFERRED_RNG As Long = &H2&
Private Const PROV_RSA_AES As Long = 24
Private Const CRYPT_VERIFYCONTEXT As Long = &HF0000000
Private Const CALG_SHA_256 As Long = &H800C&
Private Const HP_HASHVAL As Long = 2
Private Const CRYPTPROTECT_UI_FORBIDDEN As Long = &H1&

Private Declare Function BCryptGenRandom Lib "bcrypt.dll" ( _
    ByVal hAlgorithm As Long, _
    ByVal pbBuffer As Long, _
    ByVal cbBuffer As Long, _
    ByVal dwFlags As Long) As Long

Private Declare Function CryptAcquireContextW Lib "advapi32.dll" ( _
    ByRef phProv As Long, _
    ByVal pszContainer As Long, _
    ByVal pszProvider As Long, _
    ByVal dwProvType As Long, _
    ByVal dwFlags As Long) As Long

Private Declare Function CryptReleaseContext Lib "advapi32.dll" ( _
    ByVal hProv As Long, _
    ByVal dwFlags As Long) As Long

Private Declare Function CryptGenRandom Lib "advapi32.dll" ( _
    ByVal hProv As Long, _
    ByVal dwLen As Long, _
    ByVal pbBuffer As Long) As Long

Private Declare Function CryptCreateHash Lib "advapi32.dll" ( _
    ByVal hProv As Long, _
    ByVal Algid As Long, _
    ByVal hKey As Long, _
    ByVal dwFlags As Long, _
    ByRef phHash As Long) As Long

Private Declare Function CryptHashData Lib "advapi32.dll" ( _
    ByVal hHash As Long, _
    ByVal pbData As Long, _
    ByVal dwDataLen As Long, _
    ByVal dwFlags As Long) As Long

Private Declare Function CryptGetHashParam Lib "advapi32.dll" ( _
    ByVal hHash As Long, _
    ByVal dwParam As Long, _
    ByVal pbData As Long, _
    ByRef pdwDataLen As Long, _
    ByVal dwFlags As Long) As Long

Private Declare Function CryptDestroyHash Lib "advapi32.dll" ( _
    ByVal hHash As Long) As Long

Private Declare Function CryptProtectData Lib "crypt32.dll" ( _
    ByRef pDataIn As DATA_BLOB, _
    ByVal szDataDescr As Long, _
    ByVal pOptionalEntropy As Long, _
    ByVal pvReserved As Long, _
    ByVal pPromptStruct As Long, _
    ByVal dwFlags As Long, _
    ByRef pDataOut As DATA_BLOB) As Long

Private Declare Function CryptUnprotectData Lib "crypt32.dll" ( _
    ByRef pDataIn As DATA_BLOB, _
    ByVal ppszDataDescr As Long, _
    ByVal pOptionalEntropy As Long, _
    ByVal pvReserved As Long, _
    ByVal pPromptStruct As Long, _
    ByVal dwFlags As Long, _
    ByRef pDataOut As DATA_BLOB) As Long

Private Declare Function LocalFree Lib "kernel32.dll" ( _
    ByVal hMem As Long) As Long

Private Declare Sub RtlMoveMemory Lib "kernel32.dll" ( _
    ByVal pDst As Long, _
    ByVal pSrc As Long, _
    ByVal ByteLen As Long)

' Generate random bytes via Windows RNG (falls back to CryptoAPI on older systems)
Public Function GenerateRandomBytes(ByVal ByteCount As Long) As Byte()
    Dim baOut() As Byte
    Dim hProv As Long
    Dim lStatus As Long

    If ByteCount <= 0 Then
        GenerateRandomBytes = vbNullString
        Exit Function
    End If

    ReDim baOut(0 To ByteCount - 1) As Byte

    On Error Resume Next
    lStatus = BCryptGenRandom(0&, VarPtr(baOut(0)), ByteCount, BCRYPT_USE_SYSTEM_PREFERRED_RNG)
    If Err.Number = 0 And lStatus = 0 Then
        On Error GoTo 0
        GenerateRandomBytes = baOut
        Exit Function
    End If
    Err.Clear
    On Error GoTo 0

    If CryptAcquireContextW(hProv, 0&, 0&, PROV_RSA_AES, CRYPT_VERIFYCONTEXT) <> 0 Then
        Call CryptGenRandom(hProv, ByteCount, VarPtr(baOut(0)))
        Call CryptReleaseContext(hProv, 0&)
    End If

    GenerateRandomBytes = baOut
End Function

' Compute SHA-256 digest of a byte array
Public Function Sha256Bytes(ByRef Data() As Byte) As Byte()
    Dim hProv As Long
    Dim hHash As Long
    Dim baHash() As Byte
    Dim cbHash As Long
    Dim lDataLen As Long
    Dim pData As Long

    On Error GoTo Cleanup

    cbHash = 32
    ReDim baHash(0 To cbHash - 1) As Byte

    If CryptAcquireContextW(hProv, 0&, 0&, PROV_RSA_AES, CRYPT_VERIFYCONTEXT) = 0 Then
        GoTo Cleanup
    End If

    If CryptCreateHash(hProv, CALG_SHA_256, 0&, 0&, hHash) = 0 Then
        GoTo Cleanup
    End If

    If IsByteArrayPopulated(Data) Then
        lDataLen = UBound(Data) - LBound(Data) + 1
        pData = VarPtr(Data(LBound(Data)))
        If CryptHashData(hHash, pData, lDataLen, 0&) = 0 Then
            GoTo Cleanup
        End If
    Else
        If CryptHashData(hHash, 0&, 0&, 0&) = 0 Then
            GoTo Cleanup
        End If
    End If

    If CryptGetHashParam(hHash, HP_HASHVAL, VarPtr(baHash(0)), cbHash, 0&) <> 0 Then
        Sha256Bytes = baHash
    End If

Cleanup:
    If hHash <> 0 Then Call CryptDestroyHash(hHash)
    If hProv <> 0 Then Call CryptReleaseContext(hProv, 0&)
End Function

' PKCE verifier: 32 random bytes encoded as URL-safe Base64 (43 chars)
Public Function GeneratePkceVerifier() As String
    Dim baRand() As Byte
    baRand = GenerateRandomBytes(32)
    GeneratePkceVerifier = EncBase64Url(baRand, True)
End Function

' PKCE S256 challenge: SHA-256 hash of the verifier in URL-safe Base64
Public Function ComputePkceChallenge(ByVal sVerifier As String) As String
    Dim baVerifier() As Byte
    Dim baHash() As Byte

    baVerifier = StringToUtf8Bytes(sVerifier)
    baHash = Sha256Bytes(baVerifier)
    ComputePkceChallenge = EncBase64Url(baHash, True)
End Function

' Random state value checked on the OAuth callback to block CSRF
Public Function GenerateStateNonce() As String
    Dim baRand() As Byte
    baRand = GenerateRandomBytes(16)
    GenerateStateNonce = EncBase64Url(baRand, True)
End Function

' Encrypt a string for the current Windows user with DPAPI and prefix with "DPAPI:"
Public Function ProtectString(ByVal sPlain As String) As String
    Dim baPlain() As Byte
    Dim baOut() As Byte
    Dim blobIn As DATA_BLOB
    Dim blobOut As DATA_BLOB

    If Len(sPlain) = 0 Then Exit Function

    baPlain = StringToUtf8Bytes(sPlain)
    If Not IsByteArrayPopulated(baPlain) Then Exit Function

    blobIn.cbData = UBound(baPlain) - LBound(baPlain) + 1
    blobIn.pbData = VarPtr(baPlain(LBound(baPlain)))

    ' Windows allocates pbData for us; free it once copied
    If CryptProtectData(blobIn, 0&, 0&, 0&, 0&, CRYPTPROTECT_UI_FORBIDDEN, blobOut) <> 0 Then
        If blobOut.cbData > 0 And blobOut.pbData <> 0 Then
            ReDim baOut(0 To blobOut.cbData - 1) As Byte
            RtlMoveMemory VarPtr(baOut(0)), blobOut.pbData, blobOut.cbData
            ProtectString = "DPAPI:" & EncBase64(baOut)
        End If
        If blobOut.pbData <> 0 Then Call LocalFree(blobOut.pbData)
    End If
End Function

' Decrypt a "DPAPI:" string; older unencrypted strings are returned as-is
Public Function UnprotectString(ByVal sStored As String) As String
    Dim baCipher() As Byte
    Dim baOut() As Byte
    Dim blobIn As DATA_BLOB
    Dim blobOut As DATA_BLOB

    If Len(sStored) = 0 Then Exit Function

    If Left$(sStored, 6) <> "DPAPI:" Then
        UnprotectString = sStored
        Exit Function
    End If

    baCipher = DecBase64(Mid$(sStored, 7))
    If Not IsByteArrayPopulated(baCipher) Then Exit Function

    blobIn.cbData = UBound(baCipher) - LBound(baCipher) + 1
    blobIn.pbData = VarPtr(baCipher(LBound(baCipher)))

    If CryptUnprotectData(blobIn, 0&, 0&, 0&, 0&, CRYPTPROTECT_UI_FORBIDDEN, blobOut) <> 0 Then
        If blobOut.cbData > 0 And blobOut.pbData <> 0 Then
            ReDim baOut(0 To blobOut.cbData - 1) As Byte
            RtlMoveMemory VarPtr(baOut(0)), blobOut.pbData, blobOut.cbData
            UnprotectString = Utf8BytesToString(baOut)
        End If
        If blobOut.pbData <> 0 Then Call LocalFree(blobOut.pbData)
    End If
End Function

Private Function IsByteArrayPopulated(ByRef ba() As Byte) As Boolean
    Dim lLBound As Long
    Dim lUBound As Long

    On Error GoTo EmptyArr
    lLBound = LBound(ba)
    lUBound = UBound(ba)
    IsByteArrayPopulated = (lUBound >= lLBound)
    Exit Function
EmptyArr:
    IsByteArrayPopulated = False
End Function
