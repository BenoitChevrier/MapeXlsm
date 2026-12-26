VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ufAddNewMapSource 
   Caption         =   "Ajouter une nouvelle source de carte"
   ClientHeight    =   9060.001
   ClientLeft      =   100
   ClientTop       =   420
   ClientWidth     =   11820
   OleObjectBlob   =   "ufAddNewMapSource.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ufAddNewMapSource"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False






'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
' Licensed under the MapeXlsm License 1.0
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Class name    : ufAddNewMapSource
' Purpose       : the starting point of the source-authoring thread : collects what the source sheet
'                 must know before a single row is typed - its label, its groups mode, its
'                 background, its paper defaults, its data credits, its taxonomy node - and writes
'                 them into the template sheet just copied. The ribbon carries the five rungs that
'                 follow (import, check, test, add to the library, translate), which the banner at
'                 the top and the closing message name
' Depends on    : gpcTreeView, gpcTreeNode, mxMaps, mxMapsLocalizer, mxMapsPaperFormats,
'                 mxMapsTaxonomySheet
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' UfI18nID                              peI18N_CONTAINER_NAMES                  Read Only   : uf as peI18N_CONTAINER_NAME
'--------------------------------------

'--------------------------------------
' Events (Userform)
'--------------------------------------
' Private UserForm_Activate             ()                                                  : uf activation
' Private UserForm_QueryClose           (Cancel As Integer, CloseMode As Integer)           : uf closing
' Private UserForm_Terminate            ()                                                  : uf termination (no-op)
'--------------------------------------

'--------------------------------------
' Events (Controls)
'--------------------------------------
' Private CTxBox_MapLbel_KeyPress       (ByVal KeyAscii As MSForms.ReturnInteger)           : MapLbel TextBox KeyPress event handler
' Private CTxBox_MapLbel_Change         ()                                                  : map label changed : caps it at 31 characters
' Private ChkBox_BGDeflt_Click          ()                                                  : default background toggled : enables its type combobox
' Private CmdBtn_AddSMap_Click          ()                                                  : 'add' button : closes the form (QueryClose validates)
' Private coTxonmyTrvw_NodeSelected     (ByVal oNode As gpcTreeNode)                        : taxonomy node selected : tags the new source with it
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Private PopulateTaxonomySelector      ()                                                  : builds the taxonomy selector tree
' Private IsValidDataVintage            (ByVal sText As String) As Boolean                  : empty, a year (yyyy) or an existing ISO date (yyyy-mm-dd)
' Private GetText                       (ByVal sText As String)                             : Wrapper for Maps>GetText i18n function
'--------------------------------------

Option Explicit

Private WithEvents coTxonmyTrvw         As gpcTreeView
Attribute coTxonmyTrvw.VB_VarHelpID = -1
Private csSelectedTaxonomyID            As String
Private cbAdded                         As Boolean
Private Const ciTAXO_SELECTORDEPTH      As Integer = 4  'class -> country : the sheet's full depth (4 blocks)


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get UfI18nID() As peI18N_CONTAINER_NAMES
    UfI18nID = peI18N_CONTAINER_NAME_UFNEWMAPSOURCE
End Property


'----------------------------------------------------------
' Events (Userform)
'----------------------------------------------------------

Private Sub UserForm_Activate()
     
    On Error GoTo ErrH:
    
'---- Translates uform
    ThisWorkbook.Maps.MapsLocalizer.LocalizeForm Me
    
'---- Sets groups from a list by default : the common case, and the one that needs nothing more in the sheet
    Me.COptBt_GrpsDyn.Value = True

'---- Stes up comboboxes
    With Me.CmbBox_DfltOri
        .Clear
        .AddItem GetText("UFM_UFNWMSRC_CTL_VLUE_PORTRAIT")
        .List(.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = xlPortrait  ' = 1

        .AddItem GetText("UFM_UFNWMSRC_CTL_VLUE_LANDSCAPE")
        .List(.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = xlLandscape  ' = 2

        .BoundColumn = 2
        .ColumnCount = 2
        .ColumnWidths = "100 pt;0 pt"
        .ListIndex = 0 'N.B: 'Portrait' is default value
    End With

    With Me.CmbBox_DPrntFt
        .Clear
        
        Dim av As Variant, vSize As Variant
        av = ThisWorkbook.Maps.MapsPaperFormats.GetSupportedList
        For Each vSize In av
            .AddItem ThisWorkbook.Maps.MapsPaperFormats.GetLabel(CLng(vSize))
            .List(.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = CLng(vSize)
        Next
        
        .ColumnCount = 2
        .ColumnWidths = "100 pt;0 pt"
        .BoundColumn = 2
        .ListIndex = 0 'N.B: 'A4' is default value
    End With

    Me.ChkBox_BGDeflt = True
    Me.ChkBox_BGInSrc = False

    With Me.CmbBox_BgDfTyp
        .Clear

        .AddItem GetText("UFM_UFNWMSRC_CTL_VLUE_BGDNONE")
        .List(.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peOBJ_MTYPES_BGSMODE_NONE       ' = 1
        .AddItem GetText("UFM_UFNWMSRC_CTL_VLUE_OCEAN")
        .List(.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peOBJ_MTYPES_BGSMODE_OCEAN       ' = 2
        .AddItem GetText("UFM_UFNWMSRC_CTL_VLUE_BACKGROUNDFRAME")
        .List(.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peOBJ_MTYPES_BGSMODE_FRAME       ' = 3
        .AddItem GetText("UFM_UFNWMSRC_CTL_VLUE_OCEANFRAME")
        .List(.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peOBJ_MTYPES_BGSMODE_OCEANFRAME  ' = 4

        .ColumnCount = 2
        .ColumnWidths = "100 pt;0 pt"
        .BoundColumn = 2
        .ListIndex = 2

    End With
        
    With Me.CmbBox_DfltLng
        .Clear

        Dim vL
        '-- the content languages : a source is written in its territory's language
        For Each vL In ThisWorkbook.Maps.MapsLocalizer.ContentLanguages
        .AddItem ThisWorkbook.Maps.MapsLocalizer.GetLanguageLabel(CStr(vL))
            .List(.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = CStr(vL)
        Next vL

        '-- A source whose native labels are multilingual is in no particular language of this list.
        '   It declares the reserved source-language code instead, which the map language dropdown
        '   offers here as a display choice of its own.
        .AddItem GetText("PJT_MAPSLANG_OBJ_LBEL_MULTILINGUAL")
        .List(.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = ThisWorkbook.Maps.MapsLocalizer.SourceLanguageCode

        .ColumnCount = 2
        .ColumnWidths = "100 pt;0 pt"
        .BoundColumn = 2

        '-- default = interface language
        Dim i
        For i = 0 To .ListCount - 1
            If .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = ThisWorkbook.Maps.MapsLocalizer.Language Then .ListIndex = i: Exit For
        Next i
        If .ListIndex = -1 And .ListCount > 0 Then .ListIndex = 0
    End With

'---- Populates taxonomy selector
    PopulateTaxonomySelector

    Exit Sub
    
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Activate", Err.Description, Erl

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    On Error GoTo ErrH:

Dim eBgMode As peOBJ_MTYPES_BGSMODES, bDefNeeded As Boolean

    If Not cbAdded Then
        '-- the cross : the sheet is already copied into the workbook, closing deletes it - ask first.
        '   A close by code (a sheet change unloads the forms) deletes it without asking
        If CloseMode = vbFormControlMenu Then
            If MsgBox(GetText("MBX_USRWARNG_MSG_TEXT_ABANDONNEWSOURCE"), vbQuestion + vbYesNo + vbDefaultButton2, _
                      GetText("MBX_USRWARNG_MSG_TITL_ABANDONNEWSOURCE")) = vbNo Then
                Cancel = True
                GoTo ExitSub:
            End If
        End If
        ThisWorkbook.Maps.MapsSheets.DeleteSheet ActiveSheet
        GoTo ExitSub:
    End If

'---- Controls form inputs
    '-- Controls if map label is valid
    If Me.CTxBox_MapLbel = "" Then
        MsgBox GetText("MBX_USRWARNG_MSG_TEXT_SHEETNAMEMANDATORY"), vbExclamation
        Cancel = True
        GoTo ExitSub:
    End If

    '-- Controls the way background is drawn
    If Not (Me.ChkBox_BGDeflt Or Me.ChkBox_BGInSrc) Then
        MsgBox GetText("MBX_USRWARNG_MSG_TEXT_CHOOSEBGDDRAWINGMODE"), vbExclamation
        Cancel = True
        GoTo ExitSub:
    End If

    '-- Controls the data credits, all optional : the source name must not carry the separator it
    '   shares with its URL, and the vintage is a year or an existing ISO date
    If InStr(Me.CTxBox_SrcLbel.Text, ThisWorkbook.PROJECTFIELDSPLITTER) > 0 Then
        MsgBox GetText("MBX_USRWARNG_MSG_TEXT_CREDITSEPARATOR"), vbExclamation
        Cancel = True
        GoTo ExitSub:
    End If
    If Not IsValidDataVintage(Me.CTxBox_DtVntge.Text) Then
        MsgBox GetText("MBX_USRWARNG_MSG_TEXT_CREDITVINTAGEFORMAT"), vbExclamation
        Cancel = True
        GoTo ExitSub:
    End If

'---- Saves form inputs on new sheet
    Set ThisWorkbook.Maps.TestingMap = New mxMap
    With ThisWorkbook.Maps.TestingMap.MapSourceSheet
        .SourceSheetName = ActiveSheet.Name
        .IsSourceInVisibleWorkbook = True
        .AuthoringSourceCodeName = ActiveSheet.CodeName 'pin by codename : survives the tab rename done a few lines below
        .SetSettingsGroupsAreStatic Me.COptBt_GrpsSta.Value
        .SetSettingsMapLanguage Me.CmbBox_DfltLng
        eBgMode = Me.CmbBox_BgDfTyp
        bDefNeeded = Me.ChkBox_BGDeflt
        If Me.ChkBox_BGInSrc Then
            Select Case eBgMode
                Case peOBJ_MTYPES_BGSMODE_OCEAN
                    bDefNeeded = False                   'only the ocean
                Case peOBJ_MTYPES_BGSMODE_OCEANFRAME
                    eBgMode = peOBJ_MTYPES_BGSMODE_FRAME 'the ocean comes from the source : only the frame is left
            End Select
        End If
        .SetSettingsBackgroundDefaultNeeded bDefNeeded
        .SetSettingsBackgroundDefaultType eBgMode
        .SetSettingsMapLabel Me.CTxBox_MapLbel
        .SetSettingsMapDescription Trim$(Me.CTxBox_MpDscrp.Text)
        .SetSettingsDefaultPaperFormat Me.CmbBox_DPrntFt
        .SetSettingsDefaultPaperOrientation Me.CmbBox_DfltOri

        '-- data credits : optional, a user's own zoning has no provider to credit. Source and URL
        '   share one setting, "<source>|<URL>", split back by GetSettingsMapCreditSourceLabel / >SourceUrl
        .SetSettingsMapCreditSourceName Trim$(Me.CTxBox_SrcLbel.Text) & _
            IIf(Len(Trim$(Me.CTxBox_SrcLink.Text)) > 0, _
                ThisWorkbook.PROJECTFIELDSPLITTER & Trim$(Me.CTxBox_SrcLink.Text), vbNullString)
        .SetSettingsMapCreditLicence Trim$(Me.CTxBox_Licence.Text)
        .SetSettingsMapCreditAttribution Trim$(Me.CTxBox_Attribn.Text)
        .SetSettingsMapCreditSourceLastModified Trim$(Me.CTxBox_DtVntge.Text)

        If Len(csSelectedTaxonomyID) > 0 Then .SetSettingsMapTaxonomyID csSelectedTaxonomyID
        On Error Resume Next
        ActiveSheet.Name = Me.CTxBox_MapLbel
        Err.Clear: On Error GoTo ErrH:
    End With
    Set ThisWorkbook.Maps.TestingMap = Nothing

'---- the closing message names the next rung : this form is the start of a thread the ribbon
'     carries, and nothing else tells the user where to go from here. Reached on the writing path
'     only - the four Cancel = True branches above jump straight to ExitSub
    MsgBox GetText("UFM_UFNWMSRC_MSG_TEXT_SOURCESHEETADDED"), vbInformation

    GoTo ExitSub:

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_QueryClose", Err.Description, Erl

ExitSub:
'---- Tears the taxonomy tree down while its controls are still alive : each gpcTreeNodeUI
'     holds three WithEvents MSForms sinks, and unhooking them after Unload crashes Excel.
'     Was done in UserForm_Terminate, i.e. too late. Skipped when the close is cancelled
    If Cancel = 0 Then
        On Error Resume Next
        If Not coTxonmyTrvw Is Nothing Then
            coTxonmyTrvw.TerminateTree
            Set coTxonmyTrvw = Nothing
        End If
        On Error GoTo 0
    End If

End Sub

Private Sub UserForm_Terminate()

'Nothing

End Sub


'----------------------------------------------------------
' Events (Controls)
'----------------------------------------------------------

Private Sub CTxBox_MapLbel_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)

Const sInvalideChars As String = "/\?*[]:""%"
    
    If InStr(sInvalideChars, Chr(KeyAscii)) > 0 Then
        MsgBox GetText("MBX_USRWARNG_MSG_TEXT_WRONGINPUT1") & sInvalideChars & GetText("MBX_USRWARNG_MSG_TEXT_WRONGINPUT2"), vbExclamation
        KeyAscii = 0
    End If

End Sub

Private Sub CTxBox_MapLbel_Change()
Const MaxSheetNameLength = 31
    If Len(CTxBox_MapLbel.Text) > MaxSheetNameLength Then
        MsgBox GetText("MBX_USRWARNG_MSG_TEXT_CHARLIMITREACHED"), vbExclamation
        CTxBox_MapLbel.Text = Left(CTxBox_MapLbel.Text, MaxSheetNameLength)
        CTxBox_MapLbel.SelStart = Len(CTxBox_MapLbel.Text)
    End If
End Sub

Private Sub ChkBox_BGDeflt_Click()
    Me.CmbBox_BgDfTyp.Enabled = Me.ChkBox_BGDeflt
End Sub

Private Sub CmdBtn_AddSMap_Click()
    cbAdded = True
    Unload Me
End Sub

Private Sub coTxonmyTrvw_NodeSelected(ByVal oNode As gpcTreeNode)
    On Error GoTo ErrH:
    If oNode.Key = ThisWorkbook.Maps.MapsTaxonomySheet.RootNodeID Then
        csSelectedTaxonomyID = vbNullString
    Else
        csSelectedTaxonomyID = oNode.Key
    End If
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".coTxonmyTrvw_NodeSelected", Err.Description, Erl
End Sub


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Builds the taxonomy selector tree : every node, full depth (class -> country), no counts.
'                   Selecting a node tags the new source.
'-- Prerequisites : ThisWorkbook>Maps>MapsTaxonomySheet resolves ; FrameC_TaxoTrv exists
'-- Invoked       : Me>UserForm_Activate
'-- N.B           : the filling is shared with the groups matrix's node picker (mxMapsTaxonomySheet>FillTaxonomyTree);
'                   the tree view, its container and its event stay the form's
'----------------------------------------------------------
Private Sub PopulateTaxonomySelector()

    On Error GoTo ErrH:

    Set coTxonmyTrvw = New gpcTreeView
    With coTxonmyTrvw
        Set .TreeControl = Me.FrameC_TaxoTrv
        Call .NodesClear
        .CheckBoxes(bTriState:=False) = False
    End With
    ThisWorkbook.Maps.MapsTaxonomySheet.FillTaxonomyTree coTxonmyTrvw, ciTAXO_SELECTORDEPTH

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".PopulateTaxonomySelector", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : True for what the data vintage accepts : nothing, a year (yyyy), or an ISO date
'                   (yyyy-mm-dd) that exists
'-- Prerequisites : none
'-- Invoked       : Me>UserForm_QueryClose
'-- Args          : sText - the typed vintage
'-- Returns       : True when acceptable
'-- N.B           : the date is rebuilt through DateSerial and formatted back : a non-existent day
'                   (2024-02-30) rolls over to another date and fails the comparison, whatever the
'                   locale - IsDate would follow the locale
'----------------------------------------------------------
Private Function IsValidDataVintage(ByVal sText As String) As Boolean

    sText = Trim$(sText)
    Select Case True
        Case Len(sText) = 0, sText Like "####"
            IsValidDataVintage = True
        Case sText Like "####-##-##"
            IsValidDataVintage = (Format$(DateSerial(CInt(Left$(sText, 4)), CInt(Mid$(sText, 6, 2)), _
                                  CInt(Right$(sText, 2))), "yyyy-mm-dd") = sText)
    End Select

End Function

'----------------------------------------------------------
'-- Purpose       : Wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText function
'-- Prerequisites : None
'-- Invoked       : Me>CTgBtn_GrpsTyp_Click, >CTxBox_MapLbel_Change, >CTxBox_MapLbel_KeyPress,
'                   >UserForm_Activate, >UserForm_QueryClose
'-- Args          : text ID
'-- Returns       : localized text
'----------------------------------------------------------
Private Function GetText(ByVal sText As String) As String
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sText)
End Function


