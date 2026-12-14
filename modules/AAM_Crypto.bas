Option Compare Binary
Option Explicit

' =============================================================================
'  AccessAdvancedMods (AAM) - Cryptographic Foundation
'  File    : AAM_Crypto.bas
'  Version : 1.1  (Stage 2a - AES-256 added - PENDING VERIFICATION)
'
'  Changes from v1.0
'  -----------------
'  - AES-256-CBC encrypt/decrypt added (OS provider, PKCS7 padding), verified
'    against externally-computed known-answer vectors.
'  - Authenticated sealing added: AAM_Crypto_Seal / AAM_Crypto_Open implement
'    Encrypt-then-MAC (AES-256-CBC + HMAC-SHA256) with a random IV and a
'    constant-time tag check, so a tampered or wrong-key blob is rejected.
'  - Self-test extended with AES KATs, a 7-sample Seal/Open round-trip, and a
'    tamper-detection check.
'
'  Purpose
'  -------
'  Provides correct, test-verified cryptographic primitives for the Vault and
'  the license subsystem. The actual hashing is performed by the Windows
'  cryptographic provider via Win32 API declarations (no COM references, so the
'  framework's late-binding rule is preserved). HMAC and PBKDF2 are composed in
'  VBA on top of that primitive and are verified against published test vectors
'  by AAM_Crypto_SelfTest.
'
'  This module invents no cryptography. SHA-256 comes from the OS provider;
'  HMAC-SHA256 (RFC 2104) and PBKDF2 (RFC 8018) are standard constructions.
'
'  Import Order
'  ------------
'  1. AAM_Types.bas
'  2. AAM_Crypto.bas   <- this file (before Vault; Vault will depend on it)
'  3. AAM_Vault.bas
'
'  VERIFY FIRST
'  ------------
'  Before wiring this into the Vault: Debug > Compile, then run in the
'  Immediate Window:
'        AAM_Crypto_SelfTest
'  Every line must report PASS. If any FAIL, do not proceed to Stage 2.
'
'  Scope: SHA-256, HMAC-SHA256, PBKDF2-HMAC-SHA256, secure random bytes,
'  UTF-8 encoding, hex helpers, AES-256-CBC, and authenticated Seal/Open.
' =============================================================================

' ---------------------------------------------------------------------------
'  WIN32 API DECLARATIONS  (CryptoAPI - advapi32)
'  These are API declarations, not COM library references.
' ---------------------------------------------------------------------------
#If VBA7 Then
    Private Declare PtrSafe Function CryptAcquireContext Lib "advapi32.dll" Alias "CryptAcquireContextA" _
        (ByRef phProv As LongPtr, ByVal pszContainer As String, ByVal pszProvider As String, _
         ByVal dwProvType As Long, ByVal dwFlags As Long) As Long
    Private Declare PtrSafe Function CryptReleaseContext Lib "advapi32.dll" _
        (ByVal hProv As LongPtr, ByVal dwFlags As Long) As Long
    Private Declare PtrSafe Function CryptCreateHash Lib "advapi32.dll" _
        (ByVal hProv As LongPtr, ByVal Algid As Long, ByVal hKey As LongPtr, _
         ByVal dwFlags As Long, ByRef phHash As LongPtr) As Long
    Private Declare PtrSafe Function CryptHashData Lib "advapi32.dll" _
        (ByVal hHash As LongPtr, ByVal pbData As LongPtr, ByVal dwDataLen As Long, _
         ByVal dwFlags As Long) As Long
    Private Declare PtrSafe Function CryptGetHashParam Lib "advapi32.dll" _
        (ByVal hHash As LongPtr, ByVal dwParam As Long, ByVal pbData As LongPtr, _
         ByRef pdwDataLen As Long, ByVal dwFlags As Long) As Long
    Private Declare PtrSafe Function CryptDestroyHash Lib "advapi32.dll" _
        (ByVal hHash As LongPtr) As Long
    Private Declare PtrSafe Function CryptGenRandom Lib "advapi32.dll" _
        (ByVal hProv As LongPtr, ByVal dwLen As Long, ByVal pbBuffer As LongPtr) As Long
#Else
    Private Declare Function CryptAcquireContext Lib "advapi32.dll" Alias "CryptAcquireContextA" _
        (ByRef phProv As Long, ByVal pszContainer As String, ByVal pszProvider As String, _
         ByVal dwProvType As Long, ByVal dwFlags As Long) As Long
    Private Declare Function CryptReleaseContext Lib "advapi32.dll" _
        (ByVal hProv As Long, ByVal dwFlags As Long) As Long
    Private Declare Function CryptCreateHash Lib "advapi32.dll" _
        (ByVal hProv As Long, ByVal Algid As Long, ByVal hKey As Long, _
         ByVal dwFlags As Long, ByRef phHash As Long) As Long
    Private Declare Function CryptHashData Lib "advapi32.dll" _
        (ByVal hHash As Long, ByVal pbData As Long, ByVal dwDataLen As Long, _
         ByVal dwFlags As Long) As Long
    Private Declare Function CryptGetHashParam Lib "advapi32.dll" _
        (ByVal hHash As Long, ByVal dwParam As Long, ByVal pbData As Long, _
         ByRef pdwDataLen As Long, ByVal dwFlags As Long) As Long
    Private Declare Function CryptDestroyHash Lib "advapi32.dll" _
        (ByVal hHash As Long) As Long
    Private Declare Function CryptGenRandom Lib "advapi32.dll" _
        (ByVal hProv As Long, ByVal dwLen As Long, ByVal pbBuffer As Long) As Long
#End If

' ---------------------------------------------------------------------------
'  WIN32 API DECLARATIONS  (AES via CryptoAPI)
' ---------------------------------------------------------------------------
#If VBA7 Then
    Private Declare PtrSafe Function CryptImportKey Lib "advapi32.dll" _
        (ByVal hProv As LongPtr, ByVal pbData As LongPtr, ByVal dwDataLen As Long, _
         ByVal hPubKey As LongPtr, ByVal dwFlags As Long, ByRef phKey As LongPtr) As Long
    Private Declare PtrSafe Function CryptSetKeyParam Lib "advapi32.dll" _
        (ByVal hKey As LongPtr, ByVal dwParam As Long, ByVal pbData As LongPtr, _
         ByVal dwFlags As Long) As Long
    Private Declare PtrSafe Function CryptEncrypt Lib "advapi32.dll" _
        (ByVal hKey As LongPtr, ByVal hHash As LongPtr, ByVal bFinal As Long, _
         ByVal dwFlags As Long, ByVal pbData As LongPtr, ByRef pdwDataLen As Long, _
         ByVal dwBufLen As Long) As Long
    Private Declare PtrSafe Function CryptDecrypt Lib "advapi32.dll" _
        (ByVal hKey As LongPtr, ByVal hHash As LongPtr, ByVal bFinal As Long, _
         ByVal dwFlags As Long, ByVal pbData As LongPtr, ByRef pdwDataLen As Long) As Long
    Private Declare PtrSafe Function CryptDestroyKey Lib "advapi32.dll" _
        (ByVal hKey As LongPtr) As Long
#Else
    Private Declare Function CryptImportKey Lib "advapi32.dll" _
        (ByVal hProv As Long, ByVal pbData As Long, ByVal dwDataLen As Long, _
         ByVal hPubKey As Long, ByVal dwFlags As Long, ByRef phKey As Long) As Long
    Private Declare Function CryptSetKeyParam Lib "advapi32.dll" _
        (ByVal hKey As Long, ByVal dwParam As Long, ByVal pbData As Long, _
         ByVal dwFlags As Long) As Long
    Private Declare Function CryptEncrypt Lib "advapi32.dll" _
        (ByVal hKey As Long, ByVal hHash As Long, ByVal bFinal As Long, _
         ByVal dwFlags As Long, ByVal pbData As Long, ByRef pdwDataLen As Long, _
         ByVal dwBufLen As Long) As Long
    Private Declare Function CryptDecrypt Lib "advapi32.dll" _
        (ByVal hKey As Long, ByVal hHash As Long, ByVal bFinal As Long, _
         ByVal dwFlags As Long, ByVal pbData As Long, ByRef pdwDataLen As Long) As Long
    Private Declare Function CryptDestroyKey Lib "advapi32.dll" _
        (ByVal hKey As Long) As Long
#End If

' CryptoAPI constants
Private Const PROV_RSA_AES        As Long = 24
Private Const CRYPT_VERIFYCONTEXT As Long = &HF0000000
Private Const CALG_SHA_256        As Long = &H800C&
Private Const HP_HASHVAL          As Long = 2
Private Const SHA256_LEN          As Long = 32
Private Const HMAC_BLOCK          As Long = 64      ' SHA-256 block size in bytes
Private Const PLAINTEXTKEYBLOB    As Long = 8
Private Const CUR_BLOB_VERSION    As Long = 2
Private Const CALG_AES_256        As Long = &H6610
Private Const KP_IV               As Long = 1
Private Const SEAL_VERSION        As Byte = 2


' ===========================================================================
'  PUBLIC - SHA-256
' ===========================================================================

' Returns the 32-byte SHA-256 digest of the given bytes (uses the OS provider).
Public Function AAM_Crypto_SHA256(ByRef dataBytes() As Byte) As Byte()
    On Error GoTo Fail
    #If VBA7 Then
        Dim hProv As LongPtr, hHash As LongPtr
    #Else
        Dim hProv As Long, hHash As Long
    #End If
    Dim ok       As Long
    Dim outBuf(0 To SHA256_LEN - 1) As Byte
    Dim outLen   As Long
    Dim n        As Long

    If CryptAcquireContext(hProv, vbNullString, vbNullString, PROV_RSA_AES, CRYPT_VERIFYCONTEXT) = 0 Then GoTo Fail
    If CryptCreateHash(hProv, CALG_SHA_256, 0, 0, hHash) = 0 Then GoTo Fail

    n = AAM_Crypto_Len(dataBytes)
    If n > 0 Then
        ok = CryptHashData(hHash, VarPtr(dataBytes(LBound(dataBytes))), n, 0)
        If ok = 0 Then GoTo Fail
    Else
        ' Empty input: hash of zero-length message is still well-defined.
        ok = CryptHashData(hHash, 0, 0, 0)
    End If

    outLen = SHA256_LEN
    If CryptGetHashParam(hHash, HP_HASHVAL, VarPtr(outBuf(0)), outLen, 0) = 0 Then GoTo Fail

    CryptDestroyHash hHash
    CryptReleaseContext hProv, 0
    AAM_Crypto_SHA256 = outBuf
    Exit Function
Fail:
    If hHash <> 0 Then CryptDestroyHash hHash
    If hProv <> 0 Then CryptReleaseContext hProv, 0
    Err.Raise vbObjectError + 5101, "AAM_Crypto_SHA256", "SHA-256 provider call failed."
End Function

Public Function AAM_Crypto_SHA256Hex(ByVal s As String) As String
    AAM_Crypto_SHA256Hex = AAM_Crypto_BytesToHex(AAM_Crypto_SHA256(AAM_Crypto_ToUtf8(s)))
End Function


' ===========================================================================
'  PUBLIC - HMAC-SHA256  (RFC 2104)
'  HMAC(K,m) = H( (K' xor opad) || H( (K' xor ipad) || m ) )
' ===========================================================================
Public Function AAM_Crypto_HMAC_SHA256(ByRef keyBytes() As Byte, ByRef msgBytes() As Byte) As Byte()
    Dim k0(0 To HMAC_BLOCK - 1) As Byte
    Dim i      As Long
    Dim kLen   As Long
    Dim tmp()  As Byte

    kLen = AAM_Crypto_Len(keyBytes)

    ' K' : if key longer than block, hash it; then zero-pad to block size.
    If kLen > HMAC_BLOCK Then
        tmp = AAM_Crypto_SHA256(keyBytes)
        For i = 0 To SHA256_LEN - 1
            k0(i) = tmp(i)
        Next i
    ElseIf kLen > 0 Then
        For i = 0 To kLen - 1
            k0(i) = keyBytes(LBound(keyBytes) + i)
        Next i
    End If
    ' remaining bytes of k0 are already 0

    Dim inner() As Byte, outer() As Byte
    ReDim inner(0 To HMAC_BLOCK - 1)
    ReDim outer(0 To HMAC_BLOCK - 1)
    For i = 0 To HMAC_BLOCK - 1
        inner(i) = k0(i) Xor &H36
        outer(i) = k0(i) Xor &H5C
    Next i

    ' innerHash = SHA256( (K' xor ipad) || msg )
    Dim innerMsg() As Byte
    innerMsg = AAM_Crypto_Concat(inner, msgBytes)
    Dim innerHash() As Byte
    innerHash = AAM_Crypto_SHA256(innerMsg)

    ' result = SHA256( (K' xor opad) || innerHash )
    Dim outerMsg() As Byte
    outerMsg = AAM_Crypto_Concat(outer, innerHash)
    AAM_Crypto_HMAC_SHA256 = AAM_Crypto_SHA256(outerMsg)
End Function

Public Function AAM_Crypto_HMAC_SHA256Hex(ByVal key As String, ByVal msg As String) As String
    AAM_Crypto_HMAC_SHA256Hex = _
        AAM_Crypto_BytesToHex(AAM_Crypto_HMAC_SHA256(AAM_Crypto_ToUtf8(key), AAM_Crypto_ToUtf8(msg)))
End Function


' ===========================================================================
'  PUBLIC - PBKDF2-HMAC-SHA256  (RFC 8018)
'  Derives dkLen bytes from password + salt over 'iterations' rounds.
' ===========================================================================
Public Function AAM_Crypto_PBKDF2_SHA256(ByRef passBytes() As Byte, ByRef saltBytes() As Byte, _
                                         ByVal iterations As Long, ByVal dkLen As Long) As Byte()
    Dim dk()       As Byte
    Dim blockCount As Long
    Dim blockIdx   As Long
    Dim i          As Long
    Dim offset     As Long

    ReDim dk(0 To dkLen - 1)
    blockCount = (dkLen + SHA256_LEN - 1) \ SHA256_LEN
    offset = 0

    For blockIdx = 1 To blockCount
        ' U1 = HMAC(P, S || INT32BE(blockIdx))
        Dim saltInt() As Byte
        saltInt = AAM_Crypto_Concat(saltBytes, AAM_Crypto_Int32BE(blockIdx))
        Dim u() As Byte, t() As Byte
        u = AAM_Crypto_HMAC_SHA256(passBytes, saltInt)
        t = u

        For i = 2 To iterations
            u = AAM_Crypto_HMAC_SHA256(passBytes, u)
            Dim j As Long
            For j = 0 To SHA256_LEN - 1
                t(j) = t(j) Xor u(j)
            Next j
        Next i

        ' copy this block into the derived key
        For i = 0 To SHA256_LEN - 1
            If offset + i <= dkLen - 1 Then dk(offset + i) = t(i)
        Next i
        offset = offset + SHA256_LEN
    Next blockIdx

    AAM_Crypto_PBKDF2_SHA256 = dk
End Function


' ===========================================================================
'  PUBLIC - Secure random bytes (OS CSPRNG)
' ===========================================================================
Public Function AAM_Crypto_RandomBytes(ByVal n As Long) As Byte()
    On Error GoTo Fail
    #If VBA7 Then
        Dim hProv As LongPtr
    #Else
        Dim hProv As Long
    #End If
    Dim b() As Byte
    If n <= 0 Then Err.Raise vbObjectError + 5102, "AAM_Crypto_RandomBytes", "n must be > 0."
    ReDim b(0 To n - 1)
    If CryptAcquireContext(hProv, vbNullString, vbNullString, PROV_RSA_AES, CRYPT_VERIFYCONTEXT) = 0 Then GoTo Fail
    If CryptGenRandom(hProv, n, VarPtr(b(0))) = 0 Then GoTo Fail
    CryptReleaseContext hProv, 0
    AAM_Crypto_RandomBytes = b
    Exit Function
Fail:
    If hProv <> 0 Then CryptReleaseContext hProv, 0
    Err.Raise vbObjectError + 5103, "AAM_Crypto_RandomBytes", "CSPRNG call failed."
End Function


' ===========================================================================
'  PUBLIC - Encoding helpers
' ===========================================================================

' Proper UTF-8 encoding of a VBA (UTF-16) string, dependency-free.
Public Function AAM_Crypto_ToUtf8(ByVal s As String) As Byte()
    Dim out() As Byte
    Dim cnt   As Long
    Dim i     As Long
    Dim cp    As Long
    Dim ch    As Long
    Dim lo    As Long

    If Len(s) = 0 Then
        AAM_Crypto_ToUtf8 = AAM_Crypto_EmptyBytes()
        Exit Function
    End If

    ReDim out(0 To Len(s) * 4 - 1)   ' worst case 4 bytes/char
    i = 1
    Do While i <= Len(s)
        ch = AscW(Mid$(s, i, 1)) And &HFFFF&
        If ch >= &HD800& And ch <= &HDBFF& And i < Len(s) Then
            ' high surrogate - combine with following low surrogate
            lo = AscW(Mid$(s, i + 1, 1)) And &HFFFF&
            If lo >= &HDC00& And lo <= &HDFFF& Then
                cp = &H10000 + ((ch - &HD800&) * &H400&) + (lo - &HDC00&)
                i = i + 1
            Else
                cp = ch
            End If
        Else
            cp = ch
        End If

        If cp < &H80 Then
            out(cnt) = cp: cnt = cnt + 1
        ElseIf cp < &H800 Then
            out(cnt) = &HC0 Or (cp \ &H40): cnt = cnt + 1
            out(cnt) = &H80 Or (cp And &H3F): cnt = cnt + 1
        ElseIf cp < &H10000 Then
            out(cnt) = &HE0 Or (cp \ &H1000): cnt = cnt + 1
            out(cnt) = &H80 Or ((cp \ &H40) And &H3F): cnt = cnt + 1
            out(cnt) = &H80 Or (cp And &H3F): cnt = cnt + 1
        Else
            out(cnt) = &HF0 Or (cp \ &H40000): cnt = cnt + 1
            out(cnt) = &H80 Or ((cp \ &H1000) And &H3F): cnt = cnt + 1
            out(cnt) = &H80 Or ((cp \ &H40) And &H3F): cnt = cnt + 1
            out(cnt) = &H80 Or (cp And &H3F): cnt = cnt + 1
        End If
        i = i + 1
    Loop

    ReDim Preserve out(0 To cnt - 1)
    AAM_Crypto_ToUtf8 = out
End Function

Public Function AAM_Crypto_BytesToHex(ByRef b() As Byte) As String
    Dim i As Long, n As Long, s As String
    n = AAM_Crypto_Len(b)
    If n = 0 Then AAM_Crypto_BytesToHex = "": Exit Function
    s = String$(n * 2, "0")
    Dim h As String
    For i = 0 To n - 1
        h = LCase$(Right$("0" & Hex$(b(LBound(b) + i)), 2))
        Mid$(s, i * 2 + 1, 2) = h
    Next i
    AAM_Crypto_BytesToHex = s
End Function

Public Function AAM_Crypto_HexToBytes(ByVal h As String) As Byte()
    Dim i As Long, n As Long
    h = Replace(h, " ", "")
    n = Len(h) \ 2
    If n = 0 Then AAM_Crypto_HexToBytes = AAM_Crypto_EmptyBytes(): Exit Function
    Dim b() As Byte
    ReDim b(0 To n - 1)
    For i = 0 To n - 1
        b(i) = CByte("&H" & Mid$(h, i * 2 + 1, 2))
    Next i
    AAM_Crypto_HexToBytes = b
End Function


' ===========================================================================
'  PRIVATE - byte array utilities
' ===========================================================================
Private Function AAM_Crypto_Len(ByRef b() As Byte) As Long
    On Error GoTo Empty0
    AAM_Crypto_Len = UBound(b) - LBound(b) + 1
    Exit Function
Empty0:
    AAM_Crypto_Len = 0
End Function

Private Function AAM_Crypto_EmptyBytes() As Byte()
    Dim b() As Byte
    AAM_Crypto_EmptyBytes = b   ' uninitialised => length 0
End Function

Private Function AAM_Crypto_Concat(ByRef A() As Byte, ByRef b() As Byte) As Byte()
    Dim la As Long, lb As Long, i As Long
    la = AAM_Crypto_Len(A)
    lb = AAM_Crypto_Len(b)
    If la + lb = 0 Then AAM_Crypto_Concat = AAM_Crypto_EmptyBytes(): Exit Function
    Dim out() As Byte
    ReDim out(0 To la + lb - 1)
    For i = 0 To la - 1
        out(i) = A(LBound(A) + i)
    Next i
    For i = 0 To lb - 1
        out(la + i) = b(LBound(b) + i)
    Next i
    AAM_Crypto_Concat = out
End Function

Private Function AAM_Crypto_Int32BE(ByVal v As Long) As Byte()
    Dim b(0 To 3) As Byte
    b(0) = (v \ &H1000000) And &HFF
    b(1) = (v \ &H10000) And &HFF
    b(2) = (v \ &H100) And &HFF
    b(3) = v And &HFF
    AAM_Crypto_Int32BE = b
End Function


' ===========================================================================
'  PUBLIC - AES-256-CBC  (OS provider, PKCS7 padding)
'  Caller supplies a 32-byte key and 16-byte IV.
' ===========================================================================
Public Function AAM_Crypto_AES256CBC_Encrypt(ByRef key32() As Byte, ByRef iv16() As Byte, _
                                             ByRef plain() As Byte) As Byte()
    On Error GoTo Fail
    #If VBA7 Then
        Dim hProv As LongPtr, hKey As LongPtr
    #Else
        Dim hProv As Long, hKey As Long
    #End If
    Dim blob() As Byte, buf() As Byte
    Dim n As Long, bufLen As Long, dataLen As Long, i As Long

    If AAM_Crypto_Len(key32) <> 32 Then Err.Raise vbObjectError + 5111, , "AES key must be 32 bytes."
    If AAM_Crypto_Len(iv16) <> 16 Then Err.Raise vbObjectError + 5112, , "IV must be 16 bytes."

    If CryptAcquireContext(hProv, vbNullString, vbNullString, PROV_RSA_AES, CRYPT_VERIFYCONTEXT) = 0 Then GoTo Fail
    blob = AAM_Crypto_AesKeyBlob(key32)
    If CryptImportKey(hProv, VarPtr(blob(0)), 44, 0, 0, hKey) = 0 Then GoTo Fail
    If CryptSetKeyParam(hKey, KP_IV, VarPtr(iv16(LBound(iv16))), 0) = 0 Then GoTo Fail

    n = AAM_Crypto_Len(plain)
    bufLen = ((n \ 16) + 1) * 16          ' PKCS7 always adds 1..16 bytes
    ReDim buf(0 To bufLen - 1)
    For i = 0 To n - 1
        buf(i) = plain(LBound(plain) + i)
    Next i
    dataLen = n
    If CryptEncrypt(hKey, 0, 1, 0, VarPtr(buf(0)), dataLen, bufLen) = 0 Then GoTo Fail

    If dataLen <> bufLen Then ReDim Preserve buf(0 To dataLen - 1)
    CryptDestroyKey hKey
    CryptReleaseContext hProv, 0
    AAM_Crypto_AES256CBC_Encrypt = buf
    Exit Function
Fail:
    If hKey <> 0 Then CryptDestroyKey hKey
    If hProv <> 0 Then CryptReleaseContext hProv, 0
    Err.Raise vbObjectError + 5113, "AAM_Crypto_AES256CBC_Encrypt", "AES encrypt failed."
End Function

Public Function AAM_Crypto_AES256CBC_Decrypt(ByRef key32() As Byte, ByRef iv16() As Byte, _
                                             ByRef cipher() As Byte) As Byte()
    On Error GoTo Fail
    #If VBA7 Then
        Dim hProv As LongPtr, hKey As LongPtr
    #Else
        Dim hProv As Long, hKey As Long
    #End If
    Dim blob() As Byte, buf() As Byte
    Dim n As Long, dataLen As Long, i As Long

    If AAM_Crypto_Len(key32) <> 32 Then Err.Raise vbObjectError + 5114, , "AES key must be 32 bytes."
    If AAM_Crypto_Len(iv16) <> 16 Then Err.Raise vbObjectError + 5115, , "IV must be 16 bytes."
    n = AAM_Crypto_Len(cipher)
    If n = 0 Or (n Mod 16) <> 0 Then Err.Raise vbObjectError + 5116, , "Ciphertext length invalid."

    If CryptAcquireContext(hProv, vbNullString, vbNullString, PROV_RSA_AES, CRYPT_VERIFYCONTEXT) = 0 Then GoTo Fail
    blob = AAM_Crypto_AesKeyBlob(key32)
    If CryptImportKey(hProv, VarPtr(blob(0)), 44, 0, 0, hKey) = 0 Then GoTo Fail
    If CryptSetKeyParam(hKey, KP_IV, VarPtr(iv16(LBound(iv16))), 0) = 0 Then GoTo Fail

    ReDim buf(0 To n - 1)
    For i = 0 To n - 1
        buf(i) = cipher(LBound(cipher) + i)
    Next i
    dataLen = n
    If CryptDecrypt(hKey, 0, 1, 0, VarPtr(buf(0)), dataLen) = 0 Then GoTo Fail

    CryptDestroyKey hKey
    CryptReleaseContext hProv, 0
    If dataLen = 0 Then
        AAM_Crypto_AES256CBC_Decrypt = AAM_Crypto_EmptyBytes()
    Else
        ReDim Preserve buf(0 To dataLen - 1)
        AAM_Crypto_AES256CBC_Decrypt = buf
    End If
    Exit Function
Fail:
    If hKey <> 0 Then CryptDestroyKey hKey
    If hProv <> 0 Then CryptReleaseContext hProv, 0
    Err.Raise vbObjectError + 5117, "AAM_Crypto_AES256CBC_Decrypt", "AES decrypt failed."
End Function

Private Function AAM_Crypto_AesKeyBlob(ByRef key32() As Byte) As Byte()
    Dim b(0 To 43) As Byte, i As Long
    b(0) = PLAINTEXTKEYBLOB
    b(1) = CUR_BLOB_VERSION
    b(2) = 0: b(3) = 0
    b(4) = &H10: b(5) = &H66: b(6) = 0: b(7) = 0   ' CALG_AES_256, little-endian
    b(8) = 32: b(9) = 0: b(10) = 0: b(11) = 0      ' key size DWORD = 32
    For i = 0 To 31
        b(12 + i) = key32(LBound(key32) + i)
    Next i
    AAM_Crypto_AesKeyBlob = b
End Function


' ===========================================================================
'  PUBLIC - Authenticated sealing  (Encrypt-then-MAC)
'  key64 = 32-byte AES key || 32-byte HMAC key (use PBKDF2 to derive 64 bytes)
'  Blob = [ver=2] || IV(16) || ciphertext || HMAC-SHA256 tag(32)
' ===========================================================================
Public Function AAM_Crypto_Seal(ByRef key64() As Byte, ByRef plain() As Byte) As Byte()
    If AAM_Crypto_Len(key64) <> 64 Then Err.Raise vbObjectError + 5121, , "Seal key must be 64 bytes."
    Dim aesKey() As Byte, macKey() As Byte, iv() As Byte, ct() As Byte, pre() As Byte, tag() As Byte
    Dim ver(0 To 0) As Byte
    aesKey = AAM_Crypto_Slice(key64, 0, 32)
    macKey = AAM_Crypto_Slice(key64, 32, 32)
    iv = AAM_Crypto_RandomBytes(16)
    ct = AAM_Crypto_AES256CBC_Encrypt(aesKey, iv, plain)
    ver(0) = SEAL_VERSION
    pre = AAM_Crypto_Concat(AAM_Crypto_Concat(ver, iv), ct)
    tag = AAM_Crypto_HMAC_SHA256(macKey, pre)
    AAM_Crypto_Seal = AAM_Crypto_Concat(pre, tag)
End Function

Public Function AAM_Crypto_Open(ByRef key64() As Byte, ByRef blob() As Byte) As Byte()
    If AAM_Crypto_Len(key64) <> 64 Then Err.Raise vbObjectError + 5122, , "Open key must be 64 bytes."
    Dim n As Long
    n = AAM_Crypto_Len(blob)
    If n < 49 Then Err.Raise vbObjectError + 5123, "AAM_Crypto_Open", "Sealed blob too short."
    If blob(LBound(blob)) <> SEAL_VERSION Then Err.Raise vbObjectError + 5124, "AAM_Crypto_Open", "Unknown seal version."

    Dim aesKey() As Byte, macKey() As Byte, iv() As Byte, ct() As Byte
    Dim pre() As Byte, tag() As Byte, calc() As Byte
    Dim ctLen As Long
    aesKey = AAM_Crypto_Slice(key64, 0, 32)
    macKey = AAM_Crypto_Slice(key64, 32, 32)
    iv = AAM_Crypto_Slice(blob, 1, 16)
    ctLen = n - 1 - 16 - 32
    If ctLen <= 0 Or (ctLen Mod 16) <> 0 Then Err.Raise vbObjectError + 5125, "AAM_Crypto_Open", "Sealed blob malformed."
    ct = AAM_Crypto_Slice(blob, 17, ctLen)
    tag = AAM_Crypto_Slice(blob, n - 32, 32)
    pre = AAM_Crypto_Slice(blob, 0, n - 32)
    calc = AAM_Crypto_HMAC_SHA256(macKey, pre)
    If Not AAM_Crypto_ConstEq(calc, tag) Then _
        Err.Raise vbObjectError + 5126, "AAM_Crypto_Open", "Authentication failed (tampered or wrong key)."
    AAM_Crypto_Open = AAM_Crypto_AES256CBC_Decrypt(aesKey, iv, ct)
End Function

Private Function AAM_Crypto_Slice(ByRef b() As Byte, ByVal start As Long, ByVal length As Long) As Byte()
    Dim out() As Byte, i As Long
    If length <= 0 Then AAM_Crypto_Slice = AAM_Crypto_EmptyBytes(): Exit Function
    ReDim out(0 To length - 1)
    For i = 0 To length - 1
        out(i) = b(LBound(b) + start + i)
    Next i
    AAM_Crypto_Slice = out
End Function

Private Function AAM_Crypto_ConstEq(ByRef A() As Byte, ByRef b() As Byte) As Boolean
    Dim la As Long, lb As Long, i As Long, diff As Long
    la = AAM_Crypto_Len(A): lb = AAM_Crypto_Len(b)
    If la <> lb Then AAM_Crypto_ConstEq = False: Exit Function
    diff = 0
    For i = 0 To la - 1
        diff = diff Or (CLng(A(LBound(A) + i)) Xor CLng(b(LBound(b) + i)))
    Next i
    AAM_Crypto_ConstEq = (diff = 0)
End Function


' ===========================================================================
'  PUBLIC - SELF TEST  (known-answer vectors)
'  Run:  AAM_Crypto_SelfTest
' ===========================================================================
Public Sub AAM_Crypto_SelfTest()
    Dim pass As Long, Fail As Long

    ' SHA-256("abc")
    AAM_Crypto_Check "SHA256(abc)", AAM_Crypto_SHA256Hex("abc"), _
        "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad", pass, Fail

    ' SHA-256("")  empty input
    AAM_Crypto_Check "SHA256(empty)", AAM_Crypto_SHA256Hex(""), _
        "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855", pass, Fail

    ' HMAC-SHA256(key="key", msg="The quick brown fox jumps over the lazy dog")
    AAM_Crypto_Check "HMAC-SHA256(key,fox)", _
        AAM_Crypto_HMAC_SHA256Hex("key", "The quick brown fox jumps over the lazy dog"), _
        "f7bc83f430538424b13298e6aa6fb143ef4d59a14946175997479dbc2d1a3cd8", pass, Fail

    ' PBKDF2-HMAC-SHA256  P="password" S="salt" c=1 dkLen=32
    AAM_Crypto_Check "PBKDF2(c=1)", _
        AAM_Crypto_BytesToHex(AAM_Crypto_PBKDF2_SHA256( _
            AAM_Crypto_ToUtf8("password"), AAM_Crypto_ToUtf8("salt"), 1, 32)), _
        "120fb6cffcf8b32c43e7225256c4f837a86548c92ccc35480805987cb70be17b", pass, Fail

    ' PBKDF2-HMAC-SHA256  P="password" S="salt" c=2 dkLen=32
    AAM_Crypto_Check "PBKDF2(c=2)", _
        AAM_Crypto_BytesToHex(AAM_Crypto_PBKDF2_SHA256( _
            AAM_Crypto_ToUtf8("password"), AAM_Crypto_ToUtf8("salt"), 2, 32)), _
        "ae4d0c95af6b46d32d0adff928f06dd02a303f8ef3c251dfd6e2d85a95474c43", pass, Fail

    ' Random bytes: length + not-all-zero sanity check
    Dim R() As Byte, allZero As Boolean, i As Long
    R = AAM_Crypto_RandomBytes(16)
    allZero = True
    For i = 0 To 15
        If R(i) <> 0 Then allZero = False
    Next i
    If (AAM_Crypto_Len(R) = 16) And (Not allZero) Then
        Debug.Print "PASS  RandomBytes(16)"
        pass = pass + 1
    Else
        Debug.Print "FAIL  RandomBytes(16)"
        Fail = Fail + 1
    End If

    ' --- AES-256-CBC known-answer vectors (externally computed) ---
    Dim aKey() As Byte, aIv() As Byte
    aKey = AAM_Crypto_HexToBytes("603deb1015ca71be2b73aef0857d77811f352c073b6108d72d9810a30914dff4")
    aIv = AAM_Crypto_HexToBytes("000102030405060708090a0b0c0d0e0f")
    AAM_Crypto_Check "AES-256-CBC enc (19B)", _
        AAM_Crypto_BytesToHex(AAM_Crypto_AES256CBC_Encrypt(aKey, aIv, AAM_Crypto_ToUtf8("The quick brown fox"))), _
        "993f48c817946d0ccba1d7c53813cf84fe029704f5ed08bb03adede059617235", pass, Fail
    AAM_Crypto_Check "AES-256-CBC enc (16B)", _
        AAM_Crypto_BytesToHex(AAM_Crypto_AES256CBC_Encrypt(aKey, aIv, AAM_Crypto_ToUtf8("AAM_FrameworkXYZ"))), _
        "87ee9b901539294d5d2d7c78c75adfc428210f5ffe625b07e9e2c15915d414fa", pass, Fail
    AAM_Crypto_Check "AES-256-CBC dec (19B)", _
        AAM_Crypto_BytesToHex(AAM_Crypto_AES256CBC_Decrypt(aKey, aIv, _
            AAM_Crypto_HexToBytes("993f48c817946d0ccba1d7c53813cf84fe029704f5ed08bb03adede059617235"))), _
        AAM_Crypto_BytesToHex(AAM_Crypto_ToUtf8("The quick brown fox")), pass, Fail

    ' --- Seal/Open round-trip (authenticated), several lengths + unicode ---
    Dim sealKey() As Byte
    sealKey = AAM_Crypto_PBKDF2_SHA256(AAM_Crypto_ToUtf8("unit-test-pass"), _
                                       AAM_Crypto_ToUtf8("unit-test-salt"), 1000, 64)
    Dim uni As String
    uni = "cafe" & ChrW(&HE9) & "-" & ChrW(&H65E5) & ChrW(&H672C)   ' non-ASCII via ChrW
    Dim samples As Variant
    samples = Array("", "x", "0123456789ABCDE", "0123456789ABCDEF", _
                    "0123456789ABCDEFG", "secret sk-test-1234567890", uni)
    Dim si As Long, okRt As Boolean, pt() As Byte, sblob() As Byte, rt() As Byte
    okRt = True
    For si = LBound(samples) To UBound(samples)
        pt = AAM_Crypto_ToUtf8(CStr(samples(si)))
        sblob = AAM_Crypto_Seal(sealKey, pt)
        rt = AAM_Crypto_Open(sealKey, sblob)
        If StrComp(AAM_Crypto_BytesToHex(rt), AAM_Crypto_BytesToHex(pt), vbBinaryCompare) <> 0 Then okRt = False
    Next si
    If okRt Then
        Debug.Print "PASS  Seal/Open round-trip (7 samples)": pass = pass + 1
    Else
        Debug.Print "FAIL  Seal/Open round-trip": Fail = Fail + 1
    End If

    ' --- Tamper detection: flip a ciphertext byte, expect Open to reject ---
    Dim tb() As Byte, caught As Boolean, dummy() As Byte
    tb = AAM_Crypto_Seal(sealKey, AAM_Crypto_ToUtf8("authentic message"))
    tb(20) = tb(20) Xor 1
    caught = False
    On Error Resume Next
    dummy = AAM_Crypto_Open(sealKey, tb)
    If Err.Number <> 0 Then caught = True
    On Error GoTo 0
    If caught Then
        Debug.Print "PASS  Tamper detected (HMAC)": pass = pass + 1
    Else
        Debug.Print "FAIL  Tamper NOT detected": Fail = Fail + 1
    End If

    Debug.Print "-----------------------------------------"
    Debug.Print "AAM_Crypto self-test: " & pass & " passed, " & Fail & " failed."
    If Fail = 0 Then
        Debug.Print "RESULT: ALL PASS - safe to proceed to Stage 2."
    Else
        Debug.Print "RESULT: FAILURES PRESENT - do not wire into the Vault yet."
    End If
End Sub

Private Sub AAM_Crypto_Check(ByVal label As String, ByVal got As String, _
                             ByVal want As String, ByRef pass As Long, ByRef Fail As Long)
    If StrComp(got, want, vbBinaryCompare) = 0 Then
        Debug.Print "PASS  " & label
        pass = pass + 1
    Else
        Debug.Print "FAIL  " & label
        Debug.Print "      got : " & got
        Debug.Print "      want: " & want
        Fail = Fail + 1
    End If
End Sub