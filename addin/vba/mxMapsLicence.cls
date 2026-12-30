VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapsLicence"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Class name    :   mxMapsLicence
' Hierarchy     :   ThisWorkbook > mxMaps > mxMapsLicence
' Purpose       :   The licence seam : the single place that reads the licence file, parses it
'                   and answers what the regime allows. Everything the regime changes - the
'                   product line of the credits box, the deletion refusal on it, whether maps
'                   are protected at save - asks this class only.
' Depends on    :   mxMapsLibraries, fmodFilesFunctions
'
' N.B           :   tolerant by contract, against the project habit. An absent licence is the
'                   normal case, not a fault : MapeXlsm works without one. A malformed file is
'                   the user pasting something wrong, not a broken invariant - it must never
'                   stop Excel. Both answer IsValid = False and fill LastError, which the UI
'                   reports. The class still raises on what is a genuine fault : an unreadable
'                   user library, a failing file system.
'
' N.B           :   the verification is relies on RSA-2048, SHA-256,PKCS#1 v1.5, in fmodCryptoFunctions.
'                   DebugForceValid still exists, in a mxDEBUG build only, to exercise the licensed branch without a code.
'
' N.B           :   the licence code is pure ASCII - two Base64 parts joined by a dot - so nothing can
'                   re-encode it between the issuer and here. The payload it carries is UTF-8,
'                   and the signature covers those bytes : they are never re-encoded, only the
'                   licensee name is decoded, and only to be displayed.
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Public  Enum peOBJ_MXTPES_LICTYPES                                                         : what a licence grants - the TYPE field of the signed payload
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' IsValid                               Boolean                             Read-Only   : a licence is present, well-formed and signed
' LicenceType                           peOBJ_MXTPES_LICTYPES               Read-Only   : NONE / COMMERCIAL / INSTITUTIONAL / TRIAL
' IsPaidLicence                         Boolean                             Read-Only   : a valid licence of a sold type - what unlocks the settings ; a trial never does
' LicenseeName                          String                              Read-Only   : the name the licence is issued to, shown in the about box
' SeatsCount                            Long                                Read-Only   : seats the licence covers ; 0 when unknown
' UpdatesUntil                          String                              Read-Only   : ISO date, compared to the add-in version, never to the clock ; a trial's end date, only shown
' KeyID                                 String                              Read-Only   : KID of the signing key, for rotation
' LastError                             String                              Read-Only   : why the licence was refused, localized ; empty when none was found at all
' CoversThisRelease                     Boolean                             Read-Only   : the licence is paid, valid and covers this release
' ProductMentionIsMandatory             Boolean                             Read-Only   : the mention is due : no licence, or one that does not cover this release
' ShowsProductMention                   Boolean                             Read-Only   : does a map carry the product mention - always True while it is mandatory
' MapsMustBeProtected                   Boolean                             Read-Only   : must a map sheet be protected at save - always True without a paid licence
' LicenceFilePath                       String                              Read-Only   : where the licence lives ; empty when the platform has no home for it
' DebugForceValid                       Boolean                             Read-Write  : mxDEBUG only - pretends a commercial licence, to test the other branch
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  InstallLicence                (ByVal sCode As String) As Boolean              : checks a pasted code and writes it - the only way a licence reaches the disk
' Public  Refresh                       ()                                              : drops the cache - after the user pastes a licence code
' Public  Describe                      () As String                                    : one human line for the about box / the licence form
' Private RefuseCode                    (ByVal sReasonKey As String, _
'                                        ByVal sDetail As String)                       : notes why a code is refused, for the user and for the developer
' Private EnsureLoaded                  ()                                              : lazy load, once per session unless Refreshed
' Private LoadFromFile                  ()                                              : reads, parses and validates ; fills every backing field
' Private ParsePayload                  (ByRef abPayload() As Byte) As Boolean          : splits the pairs into the backing fields
' Private VerifyAndParse                (ByVal sCode As String) As Boolean              : splits, checks the signature, then reads the fields
' Private BytesToRawString              (ByRef abData() As Byte) As String              : one character per byte, nothing decoded
' Private Utf8Name                      (ByVal sRawValue As String) As String           : the name field, UTF-8 decoded for display
' Private TypeFromToken                 (ByVal sToken As String) _
'                                                           As peOBJ_MXTPES_LICTYPES    : type field -> enum ; unknown answers NONE
' Private LabelKeyOfType                (ByVal eType As peOBJ_MXTPES_LICTYPES) As String: regime -> the i18n key naming it ; raises on an uncovered member
'--------------------------------------


Option Explicit


'----- Class variables
Private cbLoaded                    As Boolean
Private cbIsValid                   As Boolean
Private ceLicenceType               As peOBJ_MXTPES_LICTYPES
Private csLicenseeName              As String
Private clSeatsCount                As Long
Private csUpdatesUntil              As String
Private csKeyID                     As String
Private csLastErrorKey              As String       'i18n key of the refusal reason ; "" when nothing was refused
#If mxDEBUG Then
Private cbDebugForceValid           As Boolean
#End If

'----- Class constants

'-- the licence lives outside every workbook : not in the .xlam, which is never saved and is
'   replaced at each version, and not in the user library, which is copied and given away
Private Const csLICENCE_FILE        As String = "license.dat"

'-- payload field names, as signed. Adding one after the first licence is issued invalidates
'   every licence already sold : the set below is the contract
Private Const csFIELD_VERSION       As String = "V"
Private Const csFIELD_KEYID         As String = "KID"
'-- the licence code is two Base64 parts joined by a dot, JWT-style : b64(payload) "."
'   b64(signature). It is therefore pure ASCII in transit, whatever the licensee name holds -
'   a code carrying an accented name would otherwise cross a mail client, a clipboard and a
'   textbox, each free to re-encode it, and the signature covers bytes
Private Const csCODE_SEPARATOR      As String = "."

'-- the public key of the issuing chain
Private Const csPUBKEY_MODULUS_B64  As String = _
    "vz/j47uaq/iibv16IW/Ea358K4a9TLvt/EBnhfWC5MJfGPbzV7vZm4k0JFw6" & _
    "kvbXnU+Ph/oJldJn6vtCGTAbzzB1IU3PXs0NuD0m7ry712UTrfbuXjQYVfDe" & _
    "0MciGmWM+oF1NMlAhBL20jDyGzjwnlcwbedv4yeHdhvBgVbsn+uQ+qMLn7Co" & _
    "1xJUg+1EsBRfKW9YOyVOUW9snDqw7sG3EhyBsShrQI9jYDeTzi00OFwKqHGh" & _
    "nsvBMJ5pbM3m/Wf5Q8sscK7EkY5ajPXrH1pmGU2pkMF7QSIh0PVSnj6TiUdI" & _
    "WzBpW89mlkZD9N12VFtwsFNZavGSF00nRrwiKnbAdQ=="
Private Const csFIELD_TYPE          As String = "TYPE"
Private Const csFIELD_NAME          As String = "NAME"
Private Const csFIELD_SEATS         As String = "SEATS"
Private Const csFIELD_UNTIL         As String = "UPDATES_UNTIL"

Private Const csTOKEN_COMMERCIAL    As String = "COMMERCIAL"
Private Const csTOKEN_INSTITUTIONAL As String = "INSTITUTIONAL"
Private Const csTOKEN_TRIAL         As String = "TRIAL"

'-- why a code is refused : i18n keys, read by Me>LastError
Private Const csREASON_UNREADABLE   As String = "PJT_MAPSLICN_MSG_TEXT_CODEUNREADABLE"      'cut or altered
Private Const csREASON_UNKNOWN      As String = "PJT_MAPSLICN_MSG_TEXT_CODEUNKNOWN"         'signed, but this version cannot use it
Private Const csREASON_PAIDKEPT     As String = "PJT_MAPSLICN_MSG_TEXT_PAIDLICENCEKEPT"     'a trial over a paid licence
Private Const csREASON_NOFOLDER     As String = "PJT_MAPSLICN_MSG_TEXT_NOLICENCEFOLDER"     'no home for the file on this platform

'-- UPDATES_UNTIL and the release date the User build stamps : both ISO, compared as strings
Private Const csISO_DATE_PATTERN    As String = "####-##-##"


'----------------------------------------------------------
' Public enumerations
'----------------------------------------------------------

'   What a licence grants. INSTITUTIONAL and COMMERCIAL grant the same rights and differ only in
'   who may hold one : behaviour keys on IsPaidLicence and on the releases covered, never on which
'   of the two it is. TRIAL extends the free evaluation period of the MapeXlsm License : it unlocks
'   nothing, it only names who evaluates and until when. Its end date travels in UPDATES_UNTIL, so
'   the signed field set is unchanged ; it is shown, never compared to the clock.
'   The type is signed so that the licence names what was granted
Public Enum peOBJ_MXTPES_LICTYPES
    peOBJ_MXTPES_LICTYPE_NONE = 0       'no code : personal use, or a code that could not be trusted
    peOBJ_MXTPES_LICTYPE_COMMERCIAL     'sold at the published price
    peOBJ_MXTPES_LICTYPE_INSTITUTIONAL  'sold on quote, to a noncommercial organization
    peOBJ_MXTPES_LICTYPE_TRIAL          'free : an evaluation the author extended, up to a stated date
End Enum


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' IsValid
''''''''''''''
Public Property Get IsValid() As Boolean
    EnsureLoaded
    IsValid = cbIsValid
End Property

''''''''''''''
' LicenceType
''''''''''''''
Public Property Get LicenceType() As peOBJ_MXTPES_LICTYPES
    EnsureLoaded
    LicenceType = ceLicenceType
End Property

''''''''''''''
' IsPaidLicence
''''''''''''''
'   What unlocks the two settings. A trial code is valid - present, well-formed, signed - and yet
'   grants none of them : every rule about rights asks this property, IsValid only says that the
'   code can be trusted
Public Property Get IsPaidLicence() As Boolean
    EnsureLoaded
    IsPaidLicence = cbIsValid And (ceLicenceType = peOBJ_MXTPES_LICTYPE_COMMERCIAL _
                                Or ceLicenceType = peOBJ_MXTPES_LICTYPE_INSTITUTIONAL)
End Property

''''''''''''''
' LicenseeName
''''''''''''''
Public Property Get LicenseeName() As String
    EnsureLoaded
    LicenseeName = csLicenseeName
End Property

''''''''''''''
' SeatsCount
''''''''''''''
Public Property Get SeatsCount() As Long
    EnsureLoaded
    SeatsCount = clSeatsCount
End Property

''''''''''''''
' UpdatesUntil
''''''''''''''
Public Property Get UpdatesUntil() As String
    EnsureLoaded
    UpdatesUntil = csUpdatesUntil
End Property

''''''''''''''
' KeyID
''''''''''''''
Public Property Get KeyID() As String
    EnsureLoaded
    KeyID = csKeyID
End Property

''''''''''''''
' LastError
''''''''''''''
Public Property Get LastError() As String
    EnsureLoaded
    If Len(csLastErrorKey) > 0 Then LastError = ThisWorkbook.Maps.MapsLocalizer.GetText(csLastErrorKey)
End Property

''''''''''''''
' ShowsProductMention
''''''''''''''
'     The mention is a setting of the licensee, not of the product : it lives in the user
'     library, the .xlam being replaced at each version and never saved. While the mention is due
'     the setting is not even read
Public Property Get ShowsProductMention() As Boolean

    On Error GoTo ErrH:

Dim sSetting As String

    If Me.ProductMentionIsMandatory Then
        ShowsProductMention = True
        Exit Property
    End If

    sSetting = ThisWorkbook.Maps.MapsLibraries.ReadUserSetting(peOBJ_MXTPES_LIBSTNG_SHOWPRODUCTMENTION)
    '-- an unset setting means "never answered" : the mention stays, the licensee turns it off
    ShowsProductMention = (Len(Trim$(sSetting)) = 0) Or (UCase$(Trim$(sSetting)) <> "FALSE")

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLicence.ShowsProductMention", Err.Description, Erl

End Property

'     The setter refuses while the mention is due - loudly. A caller offering the control then is
'     a programming fault, not a user mistake : the form greys the box, this raises
Public Property Let ShowsProductMention(ByVal bShown As Boolean)

    On Error GoTo ErrH:

    If Me.ProductMentionIsMandatory Then _
        Err.Raise peERR_ERRHDL_CODENBR_LICENCEREQUIRED, "mxMapsLicence.ShowsProductMention", _
            "The product mention can only be turned off under a licence covering this release."

    ThisWorkbook.Maps.MapsLibraries.SaveUserSetting _
        peOBJ_MXTPES_LIBSTNG_SHOWPRODUCTMENTION, IIf(bShown, "TRUE", "FALSE")

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLicence.ShowsProductMention", Err.Description, Erl

End Property

''''''''''''''
' CoversThisRelease
''''''''''''''
'   Release coverage : a licence covers every release published up to its UPDATES_UNTIL date.
'   The date compared is the one the User build stamps (ThisWorkbook>ReleaseDate), never the computer's clock.
'   False without a paid licence, hence under a trial. Any doubt answers True - a licence without a date, an
'   add-in built before the stamp or by the dev build, a date that does not read : a customer
'   who paid is never penalized for a missing piece of data
Public Property Get CoversThisRelease() As Boolean

    On Error GoTo ErrH:

Dim sRelease As String

    If Not Me.IsPaidLicence Then Exit Property

    sRelease = ThisWorkbook.ReleaseDate
    If Not (csUpdatesUntil Like csISO_DATE_PATTERN) Or Not (sRelease Like csISO_DATE_PATTERN) Then
        CoversThisRelease = True
        Exit Property
    End If

    '-- ISO dates sort as strings : no conversion to Date, hence no regional setting involved
    CoversThisRelease = (StrComp(sRelease, csUpdatesUntil, vbBinaryCompare) <= 0)

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLicence.CoversThisRelease", Err.Description, Erl

End Property

''''''''''''''
' ProductMentionIsMandatory
''''''''''''''
'   The rule every caller asks : the mention is due without a licence, and again under a licence
'    that does not cover this release. Protection does not follow it - MapsMustBeProtected keys on IsPaidLicence alone
Public Property Get ProductMentionIsMandatory() As Boolean
    ProductMentionIsMandatory = Not Me.CoversThisRelease
End Property

''''''''''''''
' MapsMustBeProtected
''''''''''''''
'   Protection at save is what keeps the credits box on a map opened without the add-in - the
'   only case where no watcher exists. Under a paid licence it is the licensee's choice ; without one,
'   trial included, it is not negotiable. Release coverage does not bring it back : re-locking the sheets of a
'   customer who paid would break workbooks already built
Public Property Get MapsMustBeProtected() As Boolean

    On Error GoTo ErrH:

Dim sSetting As String

    If Not Me.IsPaidLicence Then
        MapsMustBeProtected = True
        Exit Property
    End If

    sSetting = ThisWorkbook.Maps.MapsLibraries.ReadUserSetting(peOBJ_MXTPES_LIBSTNG_PROTECTMAPSHEETS)
    MapsMustBeProtected = (Len(Trim$(sSetting)) = 0) Or (UCase$(Trim$(sSetting)) <> "FALSE")

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLicence.MapsMustBeProtected", Err.Description, Erl

End Property

Public Property Let MapsMustBeProtected(ByVal bProtected As Boolean)

    On Error GoTo ErrH:

    If Not Me.IsPaidLicence Then _
        Err.Raise peERR_ERRHDL_CODENBR_LICENCEREQUIRED, "mxMapsLicence.MapsMustBeProtected", _
            "Map-sheet protection can only be turned off under a paid licence."

    ThisWorkbook.Maps.MapsLibraries.SaveUserSetting _
        peOBJ_MXTPES_LIBSTNG_PROTECTMAPSHEETS, IIf(bProtected, "TRUE", "FALSE")

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLicence.MapsMustBeProtected", Err.Description, Erl

End Property

''''''''''''''
' LicenceFilePath
''''''''''''''
' Where the licence lives
' In the user's own folder (fmodFilesFunctions>GetPersonalDir), empty on Mac for now
Public Property Get LicenceFilePath() As String

    On Error GoTo ErrH:

Dim sFolder As String

    sFolder = fmodFilesFunctions.GetPersonalDir()
    If Len(sFolder) = 0 Then Exit Property
    LicenceFilePath = sFolder & csLICENCE_FILE

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLicence.LicenceFilePath", Err.Description, Erl

End Property

''''''''''''''
' DebugForceValid - Dev Only
''''''''''''''
#If mxDEBUG Then
Public Property Let DebugForceValid(ByVal bForced As Boolean)
    cbDebugForceValid = bForced
    Me.Refresh
End Property

Public Property Get DebugForceValid() As Boolean
    DebugForceValid = cbDebugForceValid
End Property
#End If


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Drops the cached state so that the next read goes back to the file
'-- Prerequisites : none
'-- Invoked       : the licence form, after the user pastes a code ; Me>DebugForceValid
'-- N.B           : the licence is read once per session otherwise - it does not change under
'                   our feet, and every regime question would otherwise hit the file system
'----------------------------------------------------------
Public Sub Refresh()
    cbLoaded = False
End Sub

'----------------------------------------------------------
'-- Purpose       : The i18n key naming a regime. Every regime has a name, the default one
'                   included : a copy without a code runs under the personal-use terms of the
'                   MapeXlsm licence, which is a licence like the others
'-- Prerequisites : none
'-- Invoked       : Me>Describe
'-- Args          : eType - the regime
'-- Returns       : the i18n key of its label
'-- N.B           : fail-loud, unlike the rest of the class : a regime the Select Case does not cover is a
'                   coding fault, never a user one
'----------------------------------------------------------
Private Function LabelKeyOfType(ByVal eType As peOBJ_MXTPES_LICTYPES) As String

    Select Case eType
        Case peOBJ_MXTPES_LICTYPE_NONE:          LabelKeyOfType = "PJT_MAPSLICN_OBJ_LBEL_TYPEPERSONAL"
        Case peOBJ_MXTPES_LICTYPE_COMMERCIAL:    LabelKeyOfType = "PJT_MAPSLICN_OBJ_LBEL_TYPECOMMERCIAL"
        Case peOBJ_MXTPES_LICTYPE_INSTITUTIONAL: LabelKeyOfType = "PJT_MAPSLICN_OBJ_LBEL_TYPEINSTITUTIONAL"
        Case peOBJ_MXTPES_LICTYPE_TRIAL:         LabelKeyOfType = "PJT_MAPSLICN_OBJ_LBEL_TYPETRIAL"
        Case Else
            Err.Raise peERR_ERRHDL_CODENBR_UNKNOWNLICENCEREGIME, "mxMapsLicence.LabelKeyOfType", _
                "Licence regime " & eType & " has no label key : peOBJ_MXTPES_LICTYPES gained a " & _
                "member and this Select Case was not extended."
    End Select

End Function

'----------------------------------------------------------
'-- Purpose       : What the licence form shows about the current regime, and what the
'                   activation message repeats
'-- Prerequisites : none
'-- Invoked       : ufLicence>CmdBtn_LicActv_Click, >RefreshState
'-- Returns       : the text, already localized - one line, and a second one when the code was refused
'                   or when the licence does not cover this release
'-- N.B           : the regime is named in every case, valid licence or not
'-- N.B           : under a licence that does not cover this release, the second line is the only place
'                   that says why the mention came back and what removes it
'----------------------------------------------------------
Public Function Describe() As String

    On Error GoTo ErrH:

Dim oLoc As mxMapsLocalizer

    EnsureLoaded
    Set oLoc = ThisWorkbook.Maps.MapsLocalizer

    Describe = oLoc.GetText(LabelKeyOfType(Me.LicenceType))

    If Not cbIsValid Then
        '-- a code was pasted and refused : say why, after the regime it falls back to
        If Len(csLastErrorKey) > 0 Then Describe = Describe & vbNewLine & Me.LastError
        Exit Function
    End If

    Describe = Describe & " - " & oLoc.GetText("PJT_MAPSLICN_MSG_TEXT_LICENSEDTO") & _
               " " & csLicenseeName
    If clSeatsCount > 0 Then Describe = Describe & " (" & clSeatsCount & ")"

    '-- a trial states when the evaluation ends, and no release coverage : it covers none
    If Not Me.IsPaidLicence Then
        Describe = Describe & " - " & oLoc.GetText("PJT_MAPSLICN_OBJ_LBEL_TRIALUNTIL") & " " & csUpdatesUntil
        Exit Function
    End If

    If Len(csUpdatesUntil) > 0 Then _
        Describe = Describe & " - " & oLoc.GetText("PJT_MAPSLICN_MSG_TEXT_UPDATESUNTIL") & _
                   " " & csUpdatesUntil

    If Not Me.CoversThisRelease Then _
        Describe = Describe & vbNewLine & _
                   oLoc.GetTextWith("PJT_MAPSLICN_MSG_TEXT_RELEASENOTCOVERED", _
                                    ThisWorkbook.ReleaseDate, csUpdatesUntil)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLicence.Describe", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Notes why a code is refused : a localized sentence for the user (Me>LastError), and the
'                   technical detail in the Immediate window
'-- Prerequisites : none
'-- Invoked       : Me>LoadFromFile, >ParsePayload, >VerifyAndParse, >InstallLicence
'-- Args          : sReasonKey - the i18n key of the sentence, a csREASON constant
'                   sDetail    - what the check found, in English
'----------------------------------------------------------
Private Sub RefuseCode(ByVal sReasonKey As String, ByVal sDetail As String)

    csLastErrorKey = sReasonKey
    Debug.Print "Licence code refused : " & sDetail

End Sub

'----------------------------------------------------------
'-- Purpose       : Loads the licence once per session
'-- Prerequisites : none
'-- Invoked       : every Property Get of this class
'----------------------------------------------------------
Private Sub EnsureLoaded()

    If cbLoaded Then Exit Sub
    LoadFromFile
    cbLoaded = True

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the licence file, parses it, checks its signature, and fills every
'                   backing field. Leaves the object in the "no licence" state on any refusal
'-- Prerequisites : none
'-- Invoked       : Me>EnsureLoaded
'-- N.B           : ReadWholeFile opens for Binary, which creates the file when it is absent -
'                   hence the Dir$ guard, without which merely asking the regime would leave an
'                   empty license.dat behind (its own header says to guard upstream)
'----------------------------------------------------------
Private Sub LoadFromFile()

    On Error GoTo ErrH:

Dim sPath   As String
Dim sRaw    As String

'---- back to the "no licence" state : every refusal below simply returns
    cbIsValid = False
    ceLicenceType = peOBJ_MXTPES_LICTYPE_NONE
    csLicenseeName = vbNullString
    clSeatsCount = 0
    csUpdatesUntil = vbNullString
    csKeyID = vbNullString
    csLastErrorKey = vbNullString

#If mxDEBUG Then
    If cbDebugForceValid Then
        cbIsValid = True
        ceLicenceType = peOBJ_MXTPES_LICTYPE_COMMERCIAL
        csLicenseeName = "DEBUG"
        clSeatsCount = 1
        Exit Sub
    End If
#End If

    sPath = Me.LicenceFilePath
    If Len(sPath) = 0 Then Exit Sub                 'no home for a licence on this platform
    If Len(Dir$(sPath)) = 0 Then Exit Sub           'no licence at all : the normal case, silent

    sRaw = fmodFilesFunctions.ReadWholeFile(sPath)
    If Len(sRaw) = 0 Then
        RefuseCode csREASON_UNREADABLE, "empty licence file"
        Exit Sub
    End If

    '-- verified before being parsed : a caller can never read a licensee name that was not signed
    If Not VerifyAndParse(sRaw) Then Exit Sub       'VerifyAndParse noted the reason

    cbIsValid = True

    Exit Sub

ErrH:
    '-- a file system that fails is a fault, and it propagates
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLicence.LoadFromFile", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Splits the payload pairs into the backing fields
'-- Prerequisites : none
'-- Invoked       : Me>LoadFromFile
'-- Args          : sRaw - the file content, as read, never re-encoded
'-- Returns       : True when the payload holds every mandatory field
'-- N.B           : project separators, as every other pair list of the project
'                   (code spaces, library keys) - one grammar, one habit
'-- N.B           : an unknown field is ignored, never refused : a licence issued by a later
'                   version must still open in an older add-in, minus what it cannot read
'----------------------------------------------------------
Private Function ParsePayload(ByRef abPayload() As Byte) As Boolean

    On Error GoTo ErrH:

Dim asPairs()   As String
Dim asPair()    As String
Dim sName       As String, sValue As String
Dim sType       As String
Dim i           As Long

    '-- the payload bytes are UTF-8 : read one byte per character here, so that the fields are
    '   split on the ASCII separators, and decode only the name, and only to display it
    asPairs = Split(Trim$(BytesToRawString(abPayload)), ThisWorkbook.PROJECTFIELDSPLITTER)
    For i = LBound(asPairs) To UBound(asPairs)
        If Len(Trim$(asPairs(i))) > 0 Then
            asPair = Split(asPairs(i), ThisWorkbook.PROJECTPAIRSPLITTER, 2)
            If UBound(asPair) = 1 Then
                sName = UCase$(Trim$(asPair(0)))
                sValue = Trim$(asPair(1))
                Select Case sName
                    Case csFIELD_KEYID:  csKeyID = sValue
                    Case csFIELD_TYPE:   sType = sValue
                    Case csFIELD_NAME:   csLicenseeName = Utf8Name(sValue)
                    Case csFIELD_SEATS:  If IsNumeric(sValue) Then clSeatsCount = CLng(sValue)
                    Case csFIELD_UNTIL:  csUpdatesUntil = sValue
                    Case csFIELD_VERSION
                        '-- checked by the issuer ; kept in the signed set so that a future
                        '   version can be told apart without breaking what is already sold
                End Select
            End If
        End If
    Next i

    If Len(csLicenseeName) = 0 Then
        RefuseCode csREASON_UNKNOWN, "it names no licensee"
        Exit Function
    End If

    ceLicenceType = TypeFromToken(sType)
    If ceLicenceType = peOBJ_MXTPES_LICTYPE_NONE Then
        RefuseCode csREASON_UNKNOWN, "unknown licence type [" & sType & "]"
        Exit Function
    End If

    '-- the date is all a trial grants : without one it would be a free licence for ever
    If ceLicenceType = peOBJ_MXTPES_LICTYPE_TRIAL And Not (csUpdatesUntil Like csISO_DATE_PATTERN) Then
        ceLicenceType = peOBJ_MXTPES_LICTYPE_NONE
        RefuseCode csREASON_UNKNOWN, "trial code without an end date"
        Exit Function
    End If

    ParsePayload = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLicence.ParsePayload", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Splits a licence code, checks its signature, and only then reads its fields
'-- Prerequisites : none
'-- Invoked       : Me>LoadFromFile, >InstallLicence
'-- Args          : sCode - the two-part code, as read from the file or as pasted
'-- Returns       : True when the signature holds and the payload is well formed
'-- N.B           : the order matters : parsing first would let an unsigned name reach LicenseeName, which
'                   an about box would display
'-- N.B           : a malformed code comes from the user's paste : it is reported through Me>RefuseCode,
'                   never raised
'----------------------------------------------------------
Private Function VerifyAndParse(ByVal sCode As String) As Boolean

    On Error GoTo ErrH:

Dim abPayload() As Byte
Dim abSig()     As Byte
Dim lAt         As Long

    lAt = InStrRev(sCode, csCODE_SEPARATOR)
    If lAt = 0 Then
        RefuseCode csREASON_UNREADABLE, "no signature separator"
        Exit Function
    End If

    abPayload = fmodCryptoFunctions.fmodCrypto_Base64Decode(Left$(sCode, lAt - 1))
    abSig = fmodCryptoFunctions.fmodCrypto_Base64Decode(Mid$(sCode, lAt + Len(csCODE_SEPARATOR)))

    If Not fmodCryptoFunctions.fmodCrypto_VerifyRsaSha256(abPayload, abSig, csPUBKEY_MODULUS_B64) Then
        RefuseCode csREASON_UNREADABLE, "signature refused"
        Exit Function
    End If

    VerifyAndParse = ParsePayload(abPayload)

    Exit Function

ErrH:
    '-- Base64 raises on a stray character : here that only means the paste is not a licence
    RefuseCode csREASON_UNREADABLE, "malformed (" & Err.Description & ")"

End Function

'----------------------------------------------------------
'-- Purpose       : Checks a pasted licence code and, only if it holds, writes it to disk
'-- Prerequisites : none
'-- Invoked       : ufLicence
'-- Args          : sCode - what the user pasted
'-- Returns       : True when the licence was accepted and written ; LastError says why not
'-- N.B           : verified before being written : an invalid licence never reaches the disk,
'                   so no later session has to decide what to do with one
'-- N.B           : the file holds one code : a trial never replaces a paid licence, even one that no
'                   longer covers this release. A paid code replaces a trial, and a trial another one
'-- N.B           : the add-in writes the file itself, and that is not a convenience. A user
'                   saving a code from Notepad would add a UTF-8 BOM, whose three bytes would
'                   join the payload and break every signature - and nobody would ever find it
'----------------------------------------------------------
Public Function InstallLicence(ByVal sCode As String) As Boolean

    On Error GoTo ErrH:

Dim sClean  As String
Dim sPath   As String
Dim vBlank  As Variant
Dim sReasonKey  As String
Dim bHasPaid    As Boolean
Dim bAccepted   As Boolean

    '-- asked first : checking the pasted code overwrites the fields of the installed one
    bHasPaid = Me.IsPaidLicence
    csLastErrorKey = vbNullString

    '-- every blank goes : a code is Base64 and one dot, the licensee name travels inside the Base64,
    '   and a mail client may wrap the code with line breaks, spaces or no-break spaces
    sClean = sCode
    For Each vBlank In Array(vbCr, vbLf, vbTab, " ", ChrW(&HA0), ChrW(&H202F))
        sClean = Replace(sClean, vBlank, vbNullString)
    Next vBlank
    If Len(sClean) = 0 Then
        RefuseCode csREASON_UNREADABLE, "empty code"
        Exit Function
    End If

    bAccepted = VerifyAndParse(sClean)              'VerifyAndParse notes the reason of a refusal
    If bAccepted And bHasPaid And ceLicenceType = peOBJ_MXTPES_LICTYPE_TRIAL Then
        bAccepted = False
        RefuseCode csREASON_PAIDKEPT, "a trial cannot replace the paid licence installed"
    End If

    '-- refused : back to the installed licence, whose fields the check overwrote. Loading clears
    '   LastError, hence the reason kept aside
    If Not bAccepted Then
        sReasonKey = csLastErrorKey
        LoadFromFile
        csLastErrorKey = sReasonKey
        Exit Function
    End If

    sPath = Me.LicenceFilePath
    If Len(sPath) = 0 Then
        RefuseCode csREASON_NOFOLDER, "no home for a licence file on this platform"
        Exit Function
    End If

    fmodFilesFunctions.EnsureFolder fmodFilesFunctions.FolderOfPath(sPath)
    fmodFilesFunctions.WriteWholeFile sPath, sClean

    Me.Refresh
    InstallLicence = Me.IsValid

    Exit Function

ErrH:
    '-- writing is a file system operation : a failure there is a fault, and it propagates
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLicence.InstallLicence", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Byte array -> one character per byte, nothing decoded
'-- Invoked       : Me>ParsePayload
'-- N.B           : ChrW is used, never Chr : Chr goes through the ANSI code page and would map
'                   the bytes above 127 to other characters - the very bytes that carry UTF-8
'----------------------------------------------------------
Private Function BytesToRawString(ByRef abData() As Byte) As String

Dim sOut As String
Dim i    As Long

    If UBound(abData) < LBound(abData) Then Exit Function
    sOut = Space$(UBound(abData) - LBound(abData) + 1)
    For i = LBound(abData) To UBound(abData)
        Mid$(sOut, i - LBound(abData) + 1, 1) = ChrW$(abData(i))
    Next i
    BytesToRawString = sOut

End Function

'----------------------------------------------------------
'-- Purpose       : A raw field value (UTF-8 bytes held one per character) -> readable text
'-- Invoked       : Me>ParsePayload
'-- N.B           : only the name goes through this. Every other field is ASCII by contract,
'                   and decoding them would be work for nothing
'----------------------------------------------------------
Private Function Utf8Name(ByVal sRawValue As String) As String

Dim abBytes() As Byte
Dim i         As Long

    If Len(sRawValue) = 0 Then Exit Function
    ReDim abBytes(0 To Len(sRawValue) - 1)
    For i = 1 To Len(sRawValue)
        abBytes(i - 1) = CByte(AscW(Mid$(sRawValue, i, 1)) And &HFF&)
    Next i
    Utf8Name = fmodFilesFunctions.Utf8BytesToString(abBytes)

End Function

'----------------------------------------------------------
'-- Purpose       : Type field -> enum
'-- Prerequisites : none
'-- Invoked       : Me>ParsePayload
'-- Args          : sToken - the raw type value
'-- Returns       : the enum member ; NONE for an absent or unknown token, which refuses the
'                   licence rather than guessing what it grants
'----------------------------------------------------------
Private Function TypeFromToken(ByVal sToken As String) As peOBJ_MXTPES_LICTYPES

    Select Case UCase$(Trim$(sToken))
        Case csTOKEN_COMMERCIAL:    TypeFromToken = peOBJ_MXTPES_LICTYPE_COMMERCIAL
        Case csTOKEN_INSTITUTIONAL: TypeFromToken = peOBJ_MXTPES_LICTYPE_INSTITUTIONAL
        Case csTOKEN_TRIAL:         TypeFromToken = peOBJ_MXTPES_LICTYPE_TRIAL
        Case Else:                  TypeFromToken = peOBJ_MXTPES_LICTYPE_NONE
    End Select

End Function
