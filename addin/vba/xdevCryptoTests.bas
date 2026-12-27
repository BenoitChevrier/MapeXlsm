Attribute VB_Name = "xdevCryptoTests"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
' Licensed under the MapeXlsm License 1.0
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Module name   :   xdevCryptoTests
' Purpose       :   staged self-test of fmodCryptoFunctions,against vectors produced by
'                   dist/scripts/dev/mx_licence_issue.py.
'                   Each layer is checked on its own and in order, so the first failure names the
'                   layer instead of leaving 500 lines of new code under suspicion.
' Depends on    :   fmodCryptoFunctions
' N.B           :   run : xdevTestCryptoAll, results in the Immediate window
' N.B           :   the key below is a development key. Regenerate it before the first sale
'                   (mx_licence_issue.py keygen) and replace the constant in mxMapsLicence
' N.B           :   stop at the first failing layer. A wrong SHA-256 makes every later stage
'                   fail too, and chasing the last one wastes the staging
'
'------------------------------------------------------------------------------

Option Explicit

'-- the development public modulus, Base64, 256 bytes
Private Const csDEVKEY_MODULUS_B64 As String = _
    "sRUPT3eU8u2Affc6c9R2BE/lSs6s4A9NkvNLLeXhCFfFO22f0NrZTcUCuJqX" & _
    "imcnHcI6jvJuRBXf5IN1qmvGIaJU7JWrI8ySNid+E7lXVJ43GidrLq3/WULZ" & _
    "gDez7VvH4P9lHYI1B3x4q7z/HEf7Bl2i71FjIckbAlOZBXox439fjlnkHOXw" & _
    "+9KwRIy7nTWpTcDOfL+ye6N01RB7N7AoDSvKVGWJyjoXU5X8e4nhfj5sy7V5" & _
    "gkz+FZA9mrvnvzlS2HoMwR7Pe5tBC5DB7eojTYXnqD17PC2TBfFaRmU41hWl" & _
    "3SId5mvBZHZSVH21pkI/RCTaceICR1zW8uoAGXBrdQ=="

'-- layer 5 : one signed licence, in the two-part shape the issuer writes and mxMapsLicence reads :
'   b64(payload) "." b64(signature) - the separator is the twin of mxMapsLicence csCODE_SEPARATOR
Private Const csCODE_ASCII As String = _
    "Vj0xfEtJRD0xfFRZUEU9Q09NTUVSQ0lBTHxOQU1FPUFDTUUgU0FSTHxTRUFUUz01fFVQREFURVNfVU5USUw9MjAyNy0wOS0xNQ==." & _
    "sJ5r/JYymNkad+Rb2eb63qoZRuvSJcir3C1H/NO+ycq+6Bo0A0w5M4d/EATjv8S3+amElBAgzx8PnRJQh9v8" & _
    "Bwuc4Lw03OsNpXXmJb/TfnAGFBm+7MvpL1O69ixU1SEkYFmPITW/6b0dnMPFcME4heOyjTosrq9LOzZtoMEY" & _
    "5Q6vYsgPO3dslv9KzOnu+nE6dnbl6uPfCyDk3C1EqMJ/mFqdbWS8OWz6iaVNGSmW0sDlEv4d2DvkKCDQ1zLI" & _
    "T/H3Hl0BujAUsu6/EiSuNyY9Rfw0ak3d/tDR7adnxHz8OyTtuYD/yXVC+eMysjAjbP1np7LRHS9nhVY4xpgW" & _
    "y59rVg=="

Private Const csPAYLOAD_SHA256 As String = _
    "6fdc796daab7993a0a9927ca3386c84880586ae1e0d833da79e5bac7245ad78b"

Private mlPass As Long
Private mlFail As Long


'--------------------------------------
' Methods
'--------------------------------------

'----------------------------------------------------------
'-- Purpose       : Runs every layer, in order
'-- Invoked       : dev, from the Immediate window
'----------------------------------------------------------
Public Sub xdevTestCryptoAll()

    mlPass = 0: mlFail = 0
    Debug.Print String$(78, "=")
    Debug.Print "fmodCryptoFunctions - staged self-test - " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    Debug.Print String$(78, "=")

    TestLayer1Base64
    TestLayer2Sha256
    TestLayer3PowModSmall
    TestLayer4PowModReal
    TestLayer5Licence

    Debug.Print
    Debug.Print String$(78, "-")
    Debug.Print "  " & mlPass & " passed, " & mlFail & " FAILED"
    If mlFail > 0 Then _
        Debug.Print "  Fix the FIRST failing layer : everything after it fails as a consequence."

End Sub


'----------------------------------------------------------
'-- Purpose       : layer 1 - Base64, and the three padding cases
'----------------------------------------------------------
Private Sub TestLayer1Base64()

    Debug.Print
    Debug.Print "--- LAYER 1 : Base64 ---"
    Check "b64 'M'", BytesAsAscii(fmodCryptoFunctions.fmodCrypto_Base64Decode("TQ==")), "M"
    Check "b64 'Ma'", BytesAsAscii(fmodCryptoFunctions.fmodCrypto_Base64Decode("TWE=")), "Ma"
    Check "b64 'Map'", BytesAsAscii(fmodCryptoFunctions.fmodCrypto_Base64Decode("TWFw")), "Map"
    Check "b64 'MapeXlsm'", _
          BytesAsAscii(fmodCryptoFunctions.fmodCrypto_Base64Decode("TWFwZVhsc20=")), "MapeXlsm"

End Sub


'----------------------------------------------------------
'-- Purpose       : layer 2 - SHA-256, empty / short / multi-block
'-- N.B           : the 1000-character case is the one that exercises the block loop and the
'                   64-bit length field. A one-block implementation passes the first three
'----------------------------------------------------------
Private Sub TestLayer2Sha256()

Dim abEmpty()   As Byte

    Debug.Print
    Debug.Print "--- LAYER 2 : SHA-256 ---"
    Check "sha256('')", fmodCryptoFunctions.fmodCrypto_Sha256Hex(abEmpty), _
          "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855"
    Check "sha256('abc')", Sha256OfAscii("abc"), _
          "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad"
    Check "sha256('MapeXlsm')", Sha256OfAscii("MapeXlsm"), _
          "8c1d1d0e437e788739fe275b0006cb3d8895488693a9abcb12a011374065c823"
    Check "sha256('a' x 1000)", Sha256OfAscii(String$(1000, "a")), _
          "41edece42d63e8d9bf515a9ba6932e1c20cbc9f5a5d134645adb5db1b9737ea3"

End Sub


'----------------------------------------------------------
'-- Purpose       : layer 3 - modular exponentiation on the textbook RSA modulus
'-- N.B           : 3233 = 61 x 53. Small enough to check by hand, and it exercises exactly the
'                   same Montgomery path as the 2048-bit case - one limb instead of 137
'----------------------------------------------------------
Private Sub TestLayer3PowModSmall()

    Debug.Print
    Debug.Print "--- LAYER 3 : modexp, small modulus ---"
    Check "2^65537 mod 3233", fmodCryptoFunctions.fmodCrypto_PowMod65537Hex("02", "0ca1"), "6d8"
    Check "790^65537 mod 3233", fmodCryptoFunctions.fmodCrypto_PowMod65537Hex("0316", "0ca1"), "fd"

End Sub


'----------------------------------------------------------
'-- Purpose       : layer 4 - the same, on the real 2048-bit key : s^e mod n against the exact
'                   hex the issuing script printed. The decisive oracle of the bignum layer
'-- N.B           : if this passes and layer 5 fails, the fault is in the PKCS#1 padding check
'                   or in the digest, never in the arithmetic
'----------------------------------------------------------
Private Sub TestLayer4PowModReal()

Dim abSig()     As Byte
Dim sSigHex     As String, sModHex As String, sGot As String
Dim sExpected   As String

    Debug.Print
    Debug.Print "--- LAYER 4 : modexp, the real 2048-bit key ---"

    abSig = fmodCryptoFunctions.fmodCrypto_Base64Decode(SignatureB64())
    sSigHex = fmodCryptoFunctions.fmodCrypto_BytesToHex(abSig)
    sModHex = fmodCryptoFunctions.fmodCrypto_BytesToHex( _
                  fmodCryptoFunctions.fmodCrypto_Base64Decode(csDEVKEY_MODULUS_B64))

    '-- the PKCS#1 block, 512 hex characters, minus the three leading zeros PowMod65537Hex
    '   strips : "1" (low nibble of the 01), 404 f, "00", the 19-byte DigestInfo, the digest.
    '   404 counted on the block the issuing script printed, not derived on paper
    sExpected = "1" & String$(404, "f") & "003031300d060960864801650304020105000420" & csPAYLOAD_SHA256

    sGot = fmodCryptoFunctions.fmodCrypto_PowMod65537Hex(sSigHex, sModHex)
    Check "s^65537 mod n", sGot, sExpected
    If sGot <> sExpected Then
        Debug.Print "      got      : " & Left$(sGot, 80) & " ... " & Right$(sGot, 40)
        Debug.Print "      expected : " & Left$(sExpected, 80) & " ... " & Right$(sExpected, 40)
    End If

End Sub


'----------------------------------------------------------
'-- Purpose       : layer 5 - the whole verification, and the refusals that matter
'-- N.B           : a positive test alone proves nothing about a signature check : one that
'                   answers True unconditionally would pass it. The altered cases are the test
'----------------------------------------------------------
Private Sub TestLayer5Licence()

Dim abPayload() As Byte
Dim abSig()     As Byte
Dim sPayload    As String

    Debug.Print
    Debug.Print "--- LAYER 5 : full verification ---"

    sPayload = PayloadOf(csCODE_ASCII)
    abPayload = fmodCryptoFunctions.fmodCrypto_StringToBytes(sPayload)
    abSig = fmodCryptoFunctions.fmodCrypto_Base64Decode(SignatureB64())

    Check "payload sha256", fmodCryptoFunctions.fmodCrypto_Sha256Hex(abPayload), csPAYLOAD_SHA256

    CheckBool "genuine licence accepted", _
        fmodCryptoFunctions.fmodCrypto_VerifyRsaSha256(abPayload, abSig, csDEVKEY_MODULUS_B64), True

'---- one altered character in the payload : the seat count
    abPayload = fmodCryptoFunctions.fmodCrypto_StringToBytes(Replace(sPayload, "SEATS=5", "SEATS=9"))
    CheckBool "tampered payload refused", _
        fmodCryptoFunctions.fmodCrypto_VerifyRsaSha256(abPayload, abSig, csDEVKEY_MODULUS_B64), False

'---- one altered byte in the signature
    abPayload = fmodCryptoFunctions.fmodCrypto_StringToBytes(sPayload)
    abSig(10) = abSig(10) Xor 1
    CheckBool "tampered signature refused", _
        fmodCryptoFunctions.fmodCrypto_VerifyRsaSha256(abPayload, abSig, csDEVKEY_MODULUS_B64), False

'---- a signature of the wrong size
    Dim abShort(0 To 9) As Byte
    CheckBool "short signature refused", _
        fmodCryptoFunctions.fmodCrypto_VerifyRsaSha256(abPayload, abShort, csDEVKEY_MODULUS_B64), False

End Sub


'==============================================================================
' Helpers
'==============================================================================

Private Function PayloadOf(ByVal sCode As String) As String
Dim lAt As Long
    lAt = InStrRev(sCode, ".")
    PayloadOf = BytesAsAscii(fmodCryptoFunctions.fmodCrypto_Base64Decode(Left$(sCode, lAt - 1)))
End Function

Private Function SignatureB64() As String
Dim lAt As Long
    lAt = InStrRev(csCODE_ASCII, ".")
    SignatureB64 = Mid$(csCODE_ASCII, lAt + 1)
End Function

Private Function Sha256OfAscii(ByVal sText As String) As String
    Sha256OfAscii = fmodCryptoFunctions.fmodCrypto_Sha256Hex( _
                        fmodCryptoFunctions.fmodCrypto_StringToBytes(sText))
End Function

Private Function BytesAsAscii(ByRef abData() As Byte) As String
Dim sOut As String
Dim i As Long
    On Error Resume Next
    For i = LBound(abData) To UBound(abData)
        sOut = sOut & Chr$(abData(i))
    Next i
    BytesAsAscii = sOut
End Function

Private Sub Check(ByVal sLabel As String, ByVal sGot As String, ByVal sExpected As String)
    If sGot = sExpected Then
        mlPass = mlPass + 1
        Debug.Print "  [ok]   " & sLabel
    Else
        mlFail = mlFail + 1
        Debug.Print "  [FAIL] " & sLabel
        If Len(sGot) <= 70 Then
            Debug.Print "         got      [" & sGot & "]"
            Debug.Print "         expected [" & sExpected & "]"
        End If
    End If
End Sub

Private Sub CheckBool(ByVal sLabel As String, ByVal bGot As Boolean, ByVal bExpected As Boolean)
    If bGot = bExpected Then
        mlPass = mlPass + 1
        Debug.Print "  [ok]   " & sLabel
    Else
        mlFail = mlFail + 1
        Debug.Print "  [FAIL] " & sLabel & "  (got " & bGot & ", expected " & bExpected & ")"
    End If
End Sub
