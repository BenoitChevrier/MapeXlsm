Attribute VB_Name = "fmodCryptoFunctions"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Module name   :   fmodCryptoFunctions
' Purpose       :   What mxMapsLicence needs to check a licence, and nothing more : Base64,
'                   SHA-256, big-integer modular exponentiation with the public exponent, and
'                   PKCS#1 v1.5 verification. Pure VBA, no reference, no CNG, Mac-compatible.
' Depends on    :   fmodErrorsFunctions
'
' N.B           :   verifying only - this module can never sign. Verifying uses the public
'                   exponent 65537, i.e. 16 squarings and one multiplication ; signing uses the
'                   2048-bit private exponent, thousands of them. That asymmetry is the whole
'                   reason RSA was chosen over Ed25519 or ECDSA, whose arithmetic is heavy on
'                   both sides. Issuing is done by dist/scripts/dev/mx_licence_issue.py.
'
' N.B           :   no LongLong in 32-bit Office. Every 32-bit unsigned operation therefore goes
'                   through Double, whose 53-bit mantissa holds the intermediate products
'                   exactly. Limbs are 15 bits for the same reason : a product of two limbs is
'                   at most 2^30, and a column sum of 137 of them stays far under 2^53.
'
' N.B           :   Montgomery multiplication is used instead of a division-based reduction.
'                   Not for speed - for correctness : REDC needs no big-number division, which
'                   is where a hand-written bignum usually breaks. The price is converting into
'                   and out of the Montgomery domain, done here by repeated doubling, which
'                   needs no division either.
'
' N.B           :   staged self-test at the end of this module, dev build only (#If mxDEBUG) : run
'                   xdevTestCryptoAll after any change here, results in the Immediate window. Each
'                   layer is checked on its own and in order : a failure names the layer.
'
' N.B           :   the vectors of the self-test come from mx_licence_issue.py and carry their own
'                   development key : they are independent of the key in mxMapsLicence. Never
'                   regenerate them with the production key - the code printed would be a valid
'                   licence, and this module is published.
'
'------------------------------------------------------------------------------


'--------------------------------------
' Methods
'--------------------------------------
' Public  fmodCrypto_VerifyRsaSha256    (ByRef abMessage() As Byte, _
'                                        ByRef abSignature() As Byte, _
'                                        ByVal sModulusB64 As String) As Boolean : the whole check, the only entry point mxMapsLicence uses
' Public  fmodCrypto_Base64Decode       (ByVal sB64 As String) As Byte()         : Base64 -> bytes ; raises on a malformed input
' Public  fmodCrypto_Sha256             (ByRef abData() As Byte) As Byte()       : SHA-256 digest, 32 bytes
' Public  fmodCrypto_Sha256Hex          (ByRef abData() As Byte) As String       : the same, as lowercase hex
' Public  fmodCrypto_StringToBytes      (ByVal sText As String) As Byte()        : one char = one byte ; for text read from A binary file
' Public  fmodCrypto_BytesToHex         (ByRef abData() As Byte) As String       : lowercase hex
' Public  fmodCrypto_HexToBytes         (ByVal sHex As String) As Byte()         : the reverse, for the self-test
' Public  fmodCrypto_PowMod65537Hex     (ByVal sBaseHex As String, _
'                                        ByVal sModHex As String) As String      : base^65537 mod modulus, hex in and out - the self-test's oracle
' Public  xdevTestCryptoAll             ()                                       : the staged self-test, dev build only (#If mxDEBUG)
'--------------------------------------

Option Explicit
Option Base 0

'-- limb arithmetic : 15 bits, so that a limb product stays under 2^30
Private Const clLIMB_BITS       As Long = 15
Private Const clLIMB_BASE       As Long = 32768         '2 ^ 15
Private Const clLIMB_MASK       As Long = 32767         '2 ^ 15 - 1

'-- the public exponent, fixed by the issuing script
Private Const clPUBLIC_EXPONENT As Long = 65537         '2 ^ 16 + 1

'-- PKCS#1 v1.5 DigestInfo for SHA-256, ASN.1 DER, 19 bytes
Private Const csDIGESTINFO_SHA256 As String = "3031300d060960864801650304020105000420"

Private Const cdblTWO32         As Double = 4294967296#
Private Const cdblTWO31         As Double = 2147483648#

'-- SHA-256 round constants and initial state, kept as text : 64 + 8 Long literals would be
'   unreadable, and this is parsed once per call at a cost of nothing
Private Const csSHA256_K As String = _
    "428a2f98,71374491,b5c0fbcf,e9b5dba5,3956c25b,59f111f1,923f82a4,ab1c5ed5," & _
    "d807aa98,12835b01,243185be,550c7dc3,72be5d74,80deb1fe,9bdc06a7,c19bf174," & _
    "e49b69c1,efbe4786,0fc19dc6,240ca1cc,2de92c6f,4a7484aa,5cb0a9dc,76f988da," & _
    "983e5152,a831c66d,b00327c8,bf597fc7,c6e00bf3,d5a79147,06ca6351,14292967," & _
    "27b70a85,2e1b2138,4d2c6dfc,53380d13,650a7354,766a0abb,81c2c92e,92722c85," & _
    "a2bfe8a1,a81a664b,c24b8b70,c76c51a3,d192e819,d6990624,f40e3585,106aa070," & _
    "19a4c116,1e376c08,2748774c,34b0bcb5,391c0cb3,4ed8aa4a,5b9cca4f,682e6ff3," & _
    "748f82ee,78a5636f,84c87814,8cc70208,90befffa,a4506ceb,bef9a3f7,c67178f2"

Private Const csSHA256_H As String = _
    "6a09e667,bb67ae85,3c6ef372,a54ff53a,510e527f,9b05688c,1f83d9ab,5be0cd19"

#If mxDEBUG Then
'-- self-test vectors, dev build only
'-- a development public modulus, Base64, 256 bytes - not the key of mxMapsLicence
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
#End If


'==============================================================================
' the entry point
'==============================================================================

'----------------------------------------------------------
'-- Purpose       : Checks an RSA-2048 / SHA-256 / PKCS#1 v1.5 signature
'-- Prerequisites : the modulus is the 256 bytes of the public key, Base64-encoded
'-- Invoked       : mxMapsLicence>VerifySignature
'-- Args          : abMessage   - the signed bytes, exactly as read from the file
'                   abSignature - the signature bytes (the LIC field, Base64-decoded)
'                   sModulusB64 - the public modulus, the constant of mxMapsLicence
'-- Returns       : True when the signature checks out. False, never an error, when the licence is not
'                   valid : a wrong size, a bad padding, a mismatching digest. A malformed modulus
'                   raises : it is a fault of the program, not of the user
'-- N.B           : abMessage must be the bytes as read : re-encoding a VBA string changes the accented
'                   characters of a licensee name, and the digest would not match
'----------------------------------------------------------
Public Function fmodCrypto_VerifyRsaSha256(ByRef abMessage() As Byte, _
                                           ByRef abSignature() As Byte, _
                                           ByVal sModulusB64 As String) As Boolean

    On Error GoTo ErrH:

Dim abModulus() As Byte
Dim abEm()      As Byte
Dim abDigest()  As Byte
Dim abExpected() As Byte
Dim alN()       As Long, alS() As Long, alM() As Long
Dim lKeyLen     As Long
Dim i           As Long, lPad As Long

'---- the key : a fault here is ours, and it raises
    abModulus = fmodCrypto_Base64Decode(sModulusB64)
    lKeyLen = UBound(abModulus) - LBound(abModulus) + 1
    If lKeyLen <> 256 Then _
        Err.Raise peERR_ERRHDL_CODENBR_CRYPTOMALFORMED, "fmodCryptoFunctions.fmodCrypto_VerifyRsaSha256", _
            "The public modulus is " & lKeyLen & " bytes long, expected 256 (RSA-2048)."

'---- the signature : a wrong size only means the licence is not valid
    If UBound(abSignature) - LBound(abSignature) + 1 <> lKeyLen Then Exit Function

'---- s ^ 65537 mod n
    alN = BnFromBytes(abModulus)
    alS = BnFromBytes(abSignature)
    If BnCompare(alS, alN) >= 0 Then Exit Function      'a signature is always smaller than n
    alM = BnPowMod65537(alS, alN)
    abEm = BnToBytes(alM, lKeyLen)

'---- PKCS#1 v1.5 : 00 01 FF..FF 00 <DigestInfo> <hash>
    If abEm(0) <> &H0 Then Exit Function
    If abEm(1) <> &H1 Then Exit Function

    i = 2
    Do While i < lKeyLen
        If abEm(i) <> &HFF Then Exit Do
        i = i + 1
    Loop
    lPad = i - 2
    If lPad < 8 Then Exit Function                      'PKCS#1 demands at least 8 padding bytes
    If i >= lKeyLen Then Exit Function
    If abEm(i) <> &H0 Then Exit Function
    i = i + 1

'---- DigestInfo, then the digest itself
    abExpected = fmodCrypto_HexToBytes(csDIGESTINFO_SHA256 & fmodCrypto_Sha256Hex(abMessage))
    If lKeyLen - i <> UBound(abExpected) + 1 Then Exit Function
    For lPad = 0 To UBound(abExpected)
        If abEm(i + lPad) <> abExpected(lPad) Then Exit Function
    Next lPad

    fmodCrypto_VerifyRsaSha256 = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, _
        "fmodCryptoFunctions.fmodCrypto_VerifyRsaSha256", Err.Description, Erl

End Function


'==============================================================================
' BASE64
'==============================================================================

'----------------------------------------------------------
'-- Purpose       : Base64 -> bytes
'-- Prerequisites : none
'-- Invoked       : Me>fmodCrypto_VerifyRsaSha256 ; mxMapsLicence>VerifySignature ; the self-test
'-- Args          : sB64 - the encoded text ; whitespace and line breaks are ignored
'-- Returns       : the decoded bytes ; an empty array for an empty input
'-- N.B           : raises on a character that is not Base64. A licence code is pasted by hand,
'                   so a stray one is common - but it is the caller's job to turn that into
'                   "invalid licence", because only the caller knows what the bytes were for
'----------------------------------------------------------
Public Function fmodCrypto_Base64Decode(ByVal sB64 As String) As Byte()

    On Error GoTo ErrH:

Dim abOut()     As Byte
Dim alVal(0 To 3) As Long
Dim sClean      As String
Dim lLen        As Long, lOut As Long, lPadding As Long
Dim i           As Long, j As Long, lCount As Long
Dim lChar       As Long

    sClean = Replace(Replace(Replace(Replace(sB64, vbCr, ""), vbLf, ""), " ", ""), vbTab, "")
    lLen = Len(sClean)
    If lLen = 0 Then
        fmodCrypto_Base64Decode = MakeEmptyBytes()
        Exit Function
    End If
    If lLen Mod 4 <> 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_CRYPTOMALFORMED, "fmodCryptoFunctions.fmodCrypto_Base64Decode", _
            "Base64 length " & lLen & " is not a multiple of 4."

    If Right$(sClean, 2) = "==" Then
        lPadding = 2
    ElseIf Right$(sClean, 1) = "=" Then
        lPadding = 1
    End If

    lOut = (lLen \ 4) * 3 - lPadding
    ReDim abOut(0 To lOut - 1)

    For i = 1 To lLen Step 4
        For j = 0 To 3
            lChar = Asc(Mid$(sClean, i + j, 1))
            alVal(j) = Base64Value(lChar)
        Next j
        '-- three bytes out of four sextets
        If lCount <= lOut - 1 Then abOut(lCount) = (alVal(0) * 4 + (alVal(1) \ 16)) And &HFF
        lCount = lCount + 1
        If lCount <= lOut - 1 Then abOut(lCount) = ((alVal(1) * 16) + (alVal(2) \ 4)) And &HFF
        lCount = lCount + 1
        If lCount <= lOut - 1 Then abOut(lCount) = ((alVal(2) * 64) + alVal(3)) And &HFF
        lCount = lCount + 1
    Next i

    fmodCrypto_Base64Decode = abOut

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, _
        "fmodCryptoFunctions.fmodCrypto_Base64Decode", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : One Base64 character -> its 6-bit value
'-- Invoked       : Me>fmodCrypto_Base64Decode
'-- N.B           : "=" answers 0 : the padding bytes are dropped by the output length, so the
'                   value never reaches the result
'----------------------------------------------------------
Private Function Base64Value(ByVal lChar As Long) As Long

    Select Case lChar
        Case 65 To 90:      Base64Value = lChar - 65            'A-Z
        Case 97 To 122:     Base64Value = lChar - 97 + 26       'a-z
        Case 48 To 57:      Base64Value = lChar - 48 + 52       '0-9
        Case 43:            Base64Value = 62                    '+
        Case 47:            Base64Value = 63                    '/
        Case 61:            Base64Value = 0                     '=
        Case Else
            Err.Raise peERR_ERRHDL_CODENBR_CRYPTOMALFORMED, "fmodCryptoFunctions.Base64Value", _
                "Character " & lChar & " (" & Chr$(lChar) & ") is not Base64."
    End Select

End Function


'==============================================================================
' SHA-256
'==============================================================================

'----------------------------------------------------------
'-- Purpose       : SHA-256 of a byte array
'-- Prerequisites : none
'-- Invoked       : Me>fmodCrypto_VerifyRsaSha256, >fmodCrypto_Sha256Hex ; the self-test
'-- Args          : abData - the bytes ; an empty array is legal and has a known digest
'-- Returns       : 32 bytes
'-- N.B           : FIPS 180-4. Every 32-bit operation goes through Double, VBA having no
'                   unsigned Long and no LongLong in 32-bit Office
'----------------------------------------------------------
Public Function fmodCrypto_Sha256(ByRef abData() As Byte) As Byte()

    On Error GoTo ErrH:

Dim alK()       As Long
Dim alH()       As Long
Dim alW(0 To 63) As Long
Dim abMsg()     As Byte
Dim abOut(0 To 31) As Byte
Dim lLen        As Long, lTotal As Long, lBlocks As Long
Dim a As Long, b As Long, c As Long, d As Long
Dim e As Long, F As Long, g As Long, h As Long
Dim s0 As Long, s1 As Long, ch As Long, maj As Long, t1 As Long, t2 As Long
Dim i As Long, j As Long, lBase As Long
Dim dblBits     As Double

    alK = ParseHexList(csSHA256_K)
    alH = ParseHexList(csSHA256_H)

'---- padding : 0x80, zeros, then the bit length on 8 big-endian bytes
    lLen = SafeCount(abData)
    lTotal = lLen + 1 + 8
    lBlocks = ((lTotal + 63) \ 64)
    ReDim abMsg(0 To lBlocks * 64 - 1)
    For i = 0 To lLen - 1
        abMsg(i) = abData(LBound(abData) + i)
    Next i
    abMsg(lLen) = &H80
    dblBits = CDbl(lLen) * 8
    For i = 0 To 7
        abMsg(lBlocks * 64 - 1 - i) = CByte(dblBits - Int(dblBits / 256#) * 256#)
        dblBits = Int(dblBits / 256#)
    Next i

'---- the blocks
    For j = 0 To lBlocks - 1
        lBase = j * 64
        For i = 0 To 15
            alW(i) = BytesToU32(abMsg(lBase + i * 4), abMsg(lBase + i * 4 + 1), _
                                abMsg(lBase + i * 4 + 2), abMsg(lBase + i * 4 + 3))
        Next i
        For i = 16 To 63
            s0 = RotR32(alW(i - 15), 7) Xor RotR32(alW(i - 15), 18) Xor ShR32(alW(i - 15), 3)
            s1 = RotR32(alW(i - 2), 17) Xor RotR32(alW(i - 2), 19) Xor ShR32(alW(i - 2), 10)
            alW(i) = AddU32(AddU32(AddU32(alW(i - 16), s0), alW(i - 7)), s1)
        Next i

        a = alH(0): b = alH(1): c = alH(2): d = alH(3)
        e = alH(4): F = alH(5): g = alH(6): h = alH(7)

        For i = 0 To 63
            s1 = RotR32(e, 6) Xor RotR32(e, 11) Xor RotR32(e, 25)
            ch = (e And F) Xor ((Not e) And g)
            t1 = AddU32(AddU32(AddU32(AddU32(h, s1), ch), alK(i)), alW(i))
            s0 = RotR32(a, 2) Xor RotR32(a, 13) Xor RotR32(a, 22)
            maj = (a And b) Xor (a And c) Xor (b And c)
            t2 = AddU32(s0, maj)
            h = g: g = F: F = e
            e = AddU32(d, t1)
            d = c: c = b: b = a
            a = AddU32(t1, t2)
        Next i

        alH(0) = AddU32(alH(0), a): alH(1) = AddU32(alH(1), b)
        alH(2) = AddU32(alH(2), c): alH(3) = AddU32(alH(3), d)
        alH(4) = AddU32(alH(4), e): alH(5) = AddU32(alH(5), F)
        alH(6) = AddU32(alH(6), g): alH(7) = AddU32(alH(7), h)
    Next j

    For i = 0 To 7
        U32ToBytes alH(i), abOut, i * 4
    Next i

    fmodCrypto_Sha256 = abOut

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, _
        "fmodCryptoFunctions.fmodCrypto_Sha256", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : SHA-256 as lowercase hex
'-- Invoked       : Me>fmodCrypto_VerifyRsaSha256 ; the self-test
'----------------------------------------------------------
Public Function fmodCrypto_Sha256Hex(ByRef abData() As Byte) As String
    fmodCrypto_Sha256Hex = fmodCrypto_BytesToHex(fmodCrypto_Sha256(abData))
End Function


'==============================================================================
' big integers - 15-bit limbs, little-endian, Montgomery reduction
'==============================================================================

'----------------------------------------------------------
'-- Purpose       : base ^ 65537 mod modulus, hex in and out
'-- Prerequisites : the modulus is odd (Montgomery) and not zero. Any RSA modulus is
'-- Invoked       : the self-test - it is the oracle that validates the whole bignum layer
'-- Args          : sBaseHex, sModHex - big-endian hex, with or without leading zeros
'-- Returns       : the result as lowercase hex, without leading zeros
'----------------------------------------------------------
Public Function fmodCrypto_PowMod65537Hex(ByVal sBaseHex As String, ByVal sModHex As String) As String

    On Error GoTo ErrH:

Dim alBase()    As Long, alMod() As Long, alRes() As Long
Dim abOut()     As Byte
Dim sHex        As String

    alBase = BnFromBytes(fmodCrypto_HexToBytes(sBaseHex))
    alMod = BnFromBytes(fmodCrypto_HexToBytes(sModHex))
    alRes = BnPowMod65537(alBase, alMod)

    abOut = BnToBytes(alRes, (BnBitLength(alMod) + 7) \ 8)
    sHex = fmodCrypto_BytesToHex(abOut)
    Do While Len(sHex) > 1 And Left$(sHex, 1) = "0"
        sHex = Mid$(sHex, 2)
    Loop
    fmodCrypto_PowMod65537Hex = sHex

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, _
        "fmodCryptoFunctions.fmodCrypto_PowMod65537Hex", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : base ^ 65537 mod n, in Montgomery form throughout
'-- Prerequisites : n odd, base < n
'-- Invoked       : Me>fmodCrypto_VerifyRsaSha256, >fmodCrypto_PowMod65537Hex
'-- N.B           : 65537 = 2^16 + 1, so the whole exponentiation is sixteen squarings and one
'                   multiplication by the base - no square-and-multiply loop over the bits, no
'                   timing question, nothing to get wrong
'----------------------------------------------------------
Private Function BnPowMod65537(ByRef alBase() As Long, ByRef alN() As Long) As Long()

Dim alBaseM()   As Long, alAcc() As Long, alOne() As Long
Dim lNPrime     As Long
Dim i           As Long

    lNPrime = MontNPrime(alN(0))

    '-- into the Montgomery domain by repeated doubling : no division anywhere
    alBaseM = BnToMont(alBase, alN)

    alAcc = alBaseM
    For i = 1 To 16
        alAcc = MontMul(alAcc, alAcc, alN, lNPrime)      'x ^ (2^16)
    Next i
    alAcc = MontMul(alAcc, alBaseM, alN, lNPrime)        'x ^ (2^16 + 1)

    '-- out of the domain : multiplying by 1 in Montgomery form is the conversion back
    alOne = BnZero(UBound(alN) + 1)
    alOne(0) = 1
    BnPowMod65537 = MontMul(alAcc, alOne, alN, lNPrime)

End Function


'----------------------------------------------------------
'-- Purpose       : a * R mod n, where R = 2 ^ (15 * limbs)
'-- Prerequisites : a < n
'-- Invoked       : Me>BnPowMod65537
'-- N.B           : done by doubling 15 * limbs times rather than by computing R^2 mod n, which
'                   would need the division this module deliberately does not have. It costs one
'                   addition and one comparison per bit of the modulus - nothing, once
'----------------------------------------------------------
Private Function BnToMont(ByRef alA() As Long, ByRef alN() As Long) As Long()

Dim alX()   As Long
Dim lBits   As Long
Dim i       As Long

    alX = BnCopy(alA, UBound(alN) + 1)
    lBits = (UBound(alN) + 1) * clLIMB_BITS
    For i = 1 To lBits
        BnDoubleMod alX, alN
    Next i
    BnToMont = alX

End Function


'----------------------------------------------------------
'-- Purpose       : x = 2x mod n, in place
'-- Invoked       : Me>BnToMont
'----------------------------------------------------------
Private Sub BnDoubleMod(ByRef alX() As Long, ByRef alN() As Long)

Dim i       As Long, lCarry As Long, lVal As Long
Dim bOver   As Boolean

    lCarry = 0
    For i = 0 To UBound(alX)
        lVal = alX(i) * 2 + lCarry
        alX(i) = lVal And clLIMB_MASK
        lCarry = lVal \ clLIMB_BASE
    Next i

    '-- a carry out of the top limb means x >= R > n : subtract once, then compare as usual
    bOver = (lCarry > 0)
    If bOver Or BnCompare(alX, alN) >= 0 Then BnSubInPlace alX, alN

End Sub


'----------------------------------------------------------
'-- Purpose       : Montgomery product : a * b * R^-1 mod n (CIOS)
'-- Prerequisites : n odd, a and b < n, all three the same limb count
'-- Invoked       : Me>BnPowMod65537
'-- Args          : lNPrime - -n[0]^-1 mod 2^15
'-- N.B           : the accumulator is a Double : t(j) + a(j)*b(i) + carry can reach about 2^31,
'                   which a signed Long cannot hold. A Double holds it exactly (53-bit mantissa)
'----------------------------------------------------------
Private Function MontMul(ByRef alA() As Long, ByRef alB() As Long, _
                         ByRef alN() As Long, ByVal lNPrime As Long) As Long()

Dim alT()   As Long
Dim k       As Long, i As Long, j As Long
Dim dblAcc  As Double
Dim lCarry  As Long, lM As Long, lS As Long

    k = UBound(alN) + 1
    ReDim alT(0 To k + 1)

    For i = 0 To k - 1
        '-- t = t + a * b(i)
        lCarry = 0
        For j = 0 To k - 1
            dblAcc = CDbl(alT(j)) + CDbl(alA(j)) * CDbl(alB(i)) + CDbl(lCarry)
            lS = CLng(dblAcc - Int(dblAcc / clLIMB_BASE) * clLIMB_BASE)
            lCarry = CLng(Int(dblAcc / clLIMB_BASE))
            alT(j) = lS
        Next j
        dblAcc = CDbl(alT(k)) + CDbl(lCarry)
        alT(k) = CLng(dblAcc - Int(dblAcc / clLIMB_BASE) * clLIMB_BASE)
        alT(k + 1) = CLng(Int(dblAcc / clLIMB_BASE))

        '-- m makes the low limb vanish, which is what lets us shift instead of dividing
        lM = CLng((CDbl(alT(0)) * CDbl(lNPrime)) - Int((CDbl(alT(0)) * CDbl(lNPrime)) / clLIMB_BASE) * clLIMB_BASE)

        dblAcc = CDbl(alT(0)) + CDbl(lM) * CDbl(alN(0))
        lCarry = CLng(Int(dblAcc / clLIMB_BASE))
        For j = 1 To k - 1
            dblAcc = CDbl(alT(j)) + CDbl(lM) * CDbl(alN(j)) + CDbl(lCarry)
            alT(j - 1) = CLng(dblAcc - Int(dblAcc / clLIMB_BASE) * clLIMB_BASE)
            lCarry = CLng(Int(dblAcc / clLIMB_BASE))
        Next j
        dblAcc = CDbl(alT(k)) + CDbl(lCarry)
        alT(k - 1) = CLng(dblAcc - Int(dblAcc / clLIMB_BASE) * clLIMB_BASE)
        alT(k) = CLng(alT(k + 1) + CLng(Int(dblAcc / clLIMB_BASE)))
    Next i

    '-- the result is t / R, held in the low k limbs, and is under 2n : one conditional subtract
    Dim alOut() As Long
    ReDim alOut(0 To k - 1)
    For j = 0 To k - 1
        alOut(j) = alT(j)
    Next j
    If alT(k) > 0 Then
        BnSubInPlace alOut, alN
    ElseIf BnCompare(alOut, alN) >= 0 Then
        BnSubInPlace alOut, alN
    End If

    MontMul = alOut

End Function


'----------------------------------------------------------
'-- Purpose       : -n0^-1 mod 2^15
'-- Invoked       : Me>BnPowMod65537
'-- N.B           : found by trial rather than by Newton iteration : 32 768 candidates is
'                   nothing, and a loop nobody can misread beats four lines nobody can check
'----------------------------------------------------------
Private Function MontNPrime(ByVal lN0 As Long) As Long

Dim i As Long

    For i = 1 To clLIMB_MASK
        If ((lN0 * i) And clLIMB_MASK) = 1 Then
            MontNPrime = (clLIMB_BASE - i) And clLIMB_MASK
            Exit Function
        End If
    Next i

    Err.Raise peERR_ERRHDL_CODENBR_CRYPTOMALFORMED, "fmodCryptoFunctions.MontNPrime", _
        "The modulus is even : Montgomery reduction does not apply."

End Function


'==============================================================================
' Big-integer plumbing
'==============================================================================

Private Function BnFromBytes(ByRef abData() As Byte) As Long()

Dim alOut()     As Long
Dim lBytes      As Long, lLimbs As Long
Dim lBit        As Long, i As Long
Dim lByte       As Long, lValue As Long, lPos As Long

    lBytes = SafeCount(abData)
    If lBytes = 0 Then
        BnFromBytes = BnZero(1)
        Exit Function
    End If
    lLimbs = (lBytes * 8 + clLIMB_BITS - 1) \ clLIMB_BITS
    alOut = BnZero(lLimbs)

    '-- big-endian bytes, bit by bit into little-endian 15-bit limbs. Slow and obvious ;
    '   it runs twice per verification
    For i = 0 To lBytes - 1
        lByte = abData(LBound(abData) + i)
        For lBit = 7 To 0 Step -1
            lValue = (lByte \ (2 ^ lBit)) And 1
            If lValue = 1 Then
                lPos = (lBytes - 1 - i) * 8 + lBit
                alOut(lPos \ clLIMB_BITS) = alOut(lPos \ clLIMB_BITS) Or (2 ^ (lPos Mod clLIMB_BITS))
            End If
        Next lBit
    Next i

    BnFromBytes = alOut

End Function


Private Function BnToBytes(ByRef alA() As Long, ByVal lBytes As Long) As Byte()

Dim abOut()     As Byte
Dim i           As Long, lPos As Long, lBit As Long

    ReDim abOut(0 To lBytes - 1)
    For lPos = 0 To lBytes * 8 - 1
        i = lPos \ clLIMB_BITS
        If i <= UBound(alA) Then
            lBit = (alA(i) \ (2 ^ (lPos Mod clLIMB_BITS))) And 1
            If lBit = 1 Then
                abOut(lBytes - 1 - (lPos \ 8)) = abOut(lBytes - 1 - (lPos \ 8)) Or (2 ^ (lPos Mod 8))
            End If
        End If
    Next lPos

    BnToBytes = abOut

End Function


Private Function BnZero(ByVal lLimbs As Long) As Long()
Dim alOut() As Long
    ReDim alOut(0 To lLimbs - 1)
    BnZero = alOut
End Function


Private Function BnCopy(ByRef alA() As Long, ByVal lLimbs As Long) As Long()
Dim alOut() As Long
Dim i As Long
    alOut = BnZero(lLimbs)
    For i = 0 To UBound(alA)
        If i <= lLimbs - 1 Then alOut(i) = alA(i)
    Next i
    BnCopy = alOut
End Function


Private Function BnCompare(ByRef alA() As Long, ByRef alB() As Long) As Long
Dim i As Long, lMax As Long
Dim la As Long, lB As Long
    lMax = UBound(alA)
    If UBound(alB) > lMax Then lMax = UBound(alB)
    For i = lMax To 0 Step -1
        la = 0: lB = 0
        If i <= UBound(alA) Then la = alA(i)
        If i <= UBound(alB) Then lB = alB(i)
        If la > lB Then BnCompare = 1: Exit Function
        If la < lB Then BnCompare = -1: Exit Function
    Next i
    BnCompare = 0
End Function


Private Sub BnSubInPlace(ByRef alA() As Long, ByRef alB() As Long)
Dim i As Long, lBorrow As Long, lVal As Long, lB As Long
    lBorrow = 0
    For i = 0 To UBound(alA)
        lB = 0
        If i <= UBound(alB) Then lB = alB(i)
        lVal = alA(i) - lB - lBorrow
        If lVal < 0 Then
            lVal = lVal + clLIMB_BASE
            lBorrow = 1
        Else
            lBorrow = 0
        End If
        alA(i) = lVal
    Next i
End Sub


Private Function BnBitLength(ByRef alA() As Long) As Long
Dim i As Long, lBit As Long
    For i = UBound(alA) To 0 Step -1
        If alA(i) <> 0 Then
            For lBit = clLIMB_BITS - 1 To 0 Step -1
                If ((alA(i) \ (2 ^ lBit)) And 1) = 1 Then
                    BnBitLength = i * clLIMB_BITS + lBit + 1
                    Exit Function
                End If
            Next lBit
        End If
    Next i
    BnBitLength = 0
End Function


'==============================================================================
' Bytes, hex, and 32-bit unsigned arithmetic
'==============================================================================

'----------------------------------------------------------
'-- Purpose       : One VBA character -> one byte
'-- Prerequisites : the string comes from a binary read (fmodFilesFunctions>ReadWholeFile), so
'                   every character is already a single byte value
'-- Invoked       : mxMapsLicence>VerifySignature
'-- N.B           : AscW is used, not Asc : Asc goes through the ANSI code page and would
'                   silently map characters above 127 to something else. The whole point is that
'                   nothing is re-encoded between the file and the digest
'----------------------------------------------------------
Public Function fmodCrypto_StringToBytes(ByVal sText As String) As Byte()

Dim abOut() As Byte
Dim i       As Long, lChar As Long

    If Len(sText) = 0 Then
        fmodCrypto_StringToBytes = MakeEmptyBytes()
        Exit Function
    End If

    ReDim abOut(0 To Len(sText) - 1)
    For i = 1 To Len(sText)
        lChar = AscW(Mid$(sText, i, 1)) And &HFFFF&
        If lChar > 255 Then _
            Err.Raise peERR_ERRHDL_CODENBR_CRYPTOMALFORMED, _
                "fmodCryptoFunctions.fmodCrypto_StringToBytes", _
                "Character " & lChar & " at position " & i & " is not a single byte : the text " & _
                "was not read in binary."
        abOut(i - 1) = CByte(lChar)
    Next i

    fmodCrypto_StringToBytes = abOut

End Function


Public Function fmodCrypto_BytesToHex(ByRef abData() As Byte) As String
Dim sOut    As String
Dim i       As Long
    If SafeCount(abData) = 0 Then Exit Function
    sOut = Space$(SafeCount(abData) * 2)
    For i = 0 To SafeCount(abData) - 1
        Mid$(sOut, i * 2 + 1, 2) = Right$("0" & LCase$(Hex$(abData(LBound(abData) + i))), 2)
    Next i
    fmodCrypto_BytesToHex = sOut
End Function


Public Function fmodCrypto_HexToBytes(ByVal sHex As String) As Byte()
Dim abOut() As Byte
Dim i       As Long
    sHex = Replace(Replace(Replace(sHex, " ", ""), vbCr, ""), vbLf, "")
    If Len(sHex) Mod 2 <> 0 Then sHex = "0" & sHex
    If Len(sHex) = 0 Then
        fmodCrypto_HexToBytes = MakeEmptyBytes()
        Exit Function
    End If
    ReDim abOut(0 To Len(sHex) \ 2 - 1)
    For i = 0 To UBound(abOut)
        abOut(i) = CByte(CLng("&H" & Mid$(sHex, i * 2 + 1, 2)))
    Next i
    fmodCrypto_HexToBytes = abOut
End Function


Private Function MakeEmptyBytes() As Byte()
Dim abEmpty() As Byte
    '-- returned undimensioned on purpose : VBA has no portable zero-length Byte(), and UBound
    '   on this one raises - which is exactly what SafeCount reads as "empty". Returning a
    '   one-element array instead would make an empty input hash as a single zero byte
    MakeEmptyBytes = abEmpty
End Function


'----------------------------------------------------------
'-- Purpose       : Element count of a Byte array, 0 when it was never dimensioned
'-- Invoked       : Me, throughout
'----------------------------------------------------------
Private Function SafeCount(ByRef abData() As Byte) As Long
    On Error Resume Next
    SafeCount = UBound(abData) - LBound(abData) + 1
    If Err.Number <> 0 Then SafeCount = 0: Err.Clear
End Function

'----------------------------------------------------------
'-- Purpose       : A comma-separated list of 8-digit hex words -> Long()
'-- Invoked       : Me>fmodCrypto_Sha256
'-- N.B           : CLng is not used on these words : CLng("&Hb5c0") reads a 16-bit literal and answers
'                   -19008, and CLng("&Hb5c0&") raises a type mismatch on a string. Digit by digit into a
'                   Double is safe
'----------------------------------------------------------
Private Function ParseHexList(ByVal sList As String) As Long()
Dim asItems()   As String
Dim alOut()     As Long
Dim i           As Long
    asItems = Split(sList, ",")
    ReDim alOut(0 To UBound(asItems))
    For i = 0 To UBound(asItems)
        alOut(i) = HexWordToU32(Trim$(asItems(i)))
    Next i
    ParseHexList = alOut
End Function


'----------------------------------------------------------
'-- Purpose       : An 8-digit hex word -> its 32-bit value, as a signed Long
'-- Invoked       : Me>ParseHexList
'-- N.B           : the accumulator is a Double : the value reaches 2^32, which no Long holds
'----------------------------------------------------------
Private Function HexWordToU32(ByVal sWord As String) As Long

Dim dblValue    As Double
Dim i           As Long, lChar As Long

    For i = 1 To Len(sWord)
        lChar = Asc(LCase$(Mid$(sWord, i, 1)))
        Select Case lChar
            Case 48 To 57:      dblValue = dblValue * 16 + (lChar - 48)        '0-9
            Case 97 To 102:     dblValue = dblValue * 16 + (lChar - 87)        'a-f
            Case Else
                Err.Raise peERR_ERRHDL_CODENBR_CRYPTOMALFORMED, _
                    "fmodCryptoFunctions.HexWordToU32", _
                    "Character '" & Mid$(sWord, i, 1) & "' in '" & sWord & "' is not a hex digit."
        End Select
    Next i

    HexWordToU32 = FromU32(dblValue)

End Function

Private Function BytesToU32(ByVal b0 As Byte, ByVal b1 As Byte, _
                            ByVal b2 As Byte, ByVal b3 As Byte) As Long
    BytesToU32 = FromU32(CDbl(b0) * 16777216# + CDbl(b1) * 65536# + CDbl(b2) * 256# + CDbl(b3))
End Function


Private Sub U32ToBytes(ByVal lValue As Long, ByRef abOut() As Byte, ByVal lAt As Long)
Dim d As Double
    d = ToU32(lValue)
    abOut(lAt) = CByte(Int(d / 16777216#))
    d = d - Int(d / 16777216#) * 16777216#
    abOut(lAt + 1) = CByte(Int(d / 65536#))
    d = d - Int(d / 65536#) * 65536#
    abOut(lAt + 2) = CByte(Int(d / 256#))
    abOut(lAt + 3) = CByte(d - Int(d / 256#) * 256#)
End Sub


Private Function ToU32(ByVal lValue As Long) As Double
    If lValue < 0 Then ToU32 = CDbl(lValue) + cdblTWO32 Else ToU32 = CDbl(lValue)
End Function


Private Function FromU32(ByVal dblValue As Double) As Long
    If dblValue >= cdblTWO31 Then FromU32 = CLng(dblValue - cdblTWO32) Else FromU32 = CLng(dblValue)
End Function


Private Function AddU32(ByVal a As Long, ByVal b As Long) As Long
Dim d As Double
    d = ToU32(a) + ToU32(b)
    If d >= cdblTWO32 Then d = d - cdblTWO32
    AddU32 = FromU32(d)
End Function


Private Function ShR32(ByVal x As Long, ByVal n As Long) As Long
    If n <= 0 Then ShR32 = x: Exit Function
    If n >= 32 Then ShR32 = 0: Exit Function
    ShR32 = FromU32(Int(ToU32(x) / (2 ^ n)))
End Function


Private Function ShL32(ByVal x As Long, ByVal n As Long) As Long
Dim d As Double
    If n <= 0 Then ShL32 = x: Exit Function
    If n >= 32 Then ShL32 = 0: Exit Function
    d = ToU32(x) * (2 ^ n)
    d = d - Int(d / cdblTWO32) * cdblTWO32
    ShL32 = FromU32(d)
End Function


Private Function RotR32(ByVal x As Long, ByVal n As Long) As Long
    RotR32 = ShR32(x, n) Or ShL32(x, 32 - n)
End Function


'==============================================================================
' the staged self-test - dev build only
'==============================================================================
#If mxDEBUG Then

'----------------------------------------------------------
'-- Purpose       : Runs every layer, in order
'-- Invoked       : dev, from the Immediate window
'-- N.B           : stop at the first failing layer. A wrong SHA-256 makes every later stage fail
'                   too, and chasing the last one wastes the staging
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
    Check "b64 'M'", BytesAsAscii(fmodCrypto_Base64Decode("TQ==")), "M"
    Check "b64 'Ma'", BytesAsAscii(fmodCrypto_Base64Decode("TWE=")), "Ma"
    Check "b64 'Map'", BytesAsAscii(fmodCrypto_Base64Decode("TWFw")), "Map"
    Check "b64 'MapeXlsm'", _
          BytesAsAscii(fmodCrypto_Base64Decode("TWFwZVhsc20=")), "MapeXlsm"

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
    Check "sha256('')", fmodCrypto_Sha256Hex(abEmpty), _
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
    Check "2^65537 mod 3233", fmodCrypto_PowMod65537Hex("02", "0ca1"), "6d8"
    Check "790^65537 mod 3233", fmodCrypto_PowMod65537Hex("0316", "0ca1"), "fd"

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

    abSig = fmodCrypto_Base64Decode(SignatureB64())
    sSigHex = fmodCrypto_BytesToHex(abSig)
    sModHex = fmodCrypto_BytesToHex( _
                  fmodCrypto_Base64Decode(csDEVKEY_MODULUS_B64))

    '-- the PKCS#1 block, 512 hex characters, minus the three leading zeros PowMod65537Hex
    '   strips : "1" (low nibble of the 01), 404 f, "00", the 19-byte DigestInfo, the digest.
    '   404 counted on the block the issuing script printed, not derived on paper
    sExpected = "1" & String$(404, "f") & "003031300d060960864801650304020105000420" & csPAYLOAD_SHA256

    sGot = fmodCrypto_PowMod65537Hex(sSigHex, sModHex)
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
    abPayload = fmodCrypto_StringToBytes(sPayload)
    abSig = fmodCrypto_Base64Decode(SignatureB64())

    Check "payload sha256", fmodCrypto_Sha256Hex(abPayload), csPAYLOAD_SHA256

    CheckBool "genuine licence accepted", _
        fmodCrypto_VerifyRsaSha256(abPayload, abSig, csDEVKEY_MODULUS_B64), True

'---- one altered character in the payload : the seat count
    abPayload = fmodCrypto_StringToBytes(Replace(sPayload, "SEATS=5", "SEATS=9"))
    CheckBool "tampered payload refused", _
        fmodCrypto_VerifyRsaSha256(abPayload, abSig, csDEVKEY_MODULUS_B64), False

'---- one altered byte in the signature
    abPayload = fmodCrypto_StringToBytes(sPayload)
    abSig(10) = abSig(10) Xor 1
    CheckBool "tampered signature refused", _
        fmodCrypto_VerifyRsaSha256(abPayload, abSig, csDEVKEY_MODULUS_B64), False

'---- a signature of the wrong size
    Dim abShort(0 To 9) As Byte
    CheckBool "short signature refused", _
        fmodCrypto_VerifyRsaSha256(abPayload, abShort, csDEVKEY_MODULUS_B64), False

End Sub


'------------------------------------------------------------------------------
' Helpers of the self-test
'------------------------------------------------------------------------------

Private Function PayloadOf(ByVal sCode As String) As String
Dim lAt As Long
    lAt = InStrRev(sCode, ".")
    PayloadOf = BytesAsAscii(fmodCrypto_Base64Decode(Left$(sCode, lAt - 1)))
End Function

Private Function SignatureB64() As String
Dim lAt As Long
    lAt = InStrRev(csCODE_ASCII, ".")
    SignatureB64 = Mid$(csCODE_ASCII, lAt + 1)
End Function

Private Function Sha256OfAscii(ByVal sText As String) As String
    Sha256OfAscii = fmodCrypto_Sha256Hex( _
                        fmodCrypto_StringToBytes(sText))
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

#End If

