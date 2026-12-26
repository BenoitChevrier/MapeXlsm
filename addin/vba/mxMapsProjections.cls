VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapsProjections"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
' Licensed under the MapeXlsm License 1.0
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Class name    : mxMapsProjections
' Hierarchy     : ThisWorkbook > mxMaps > mxMapsProjections
' Purpose       : Single source of truth for the user-exposed map projections (code -> localized label).
'                 To add a projection : add a Case in GetLabel and in GetConservedProperty.
' Depends on    : mxMaps, mxMapsLocalizer, mxGeoCodedShapes (peOBJ_MAPSRC_PJNTYPES)
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Public Enum peOBJ_MAPSRC_PJNTYPES                                                     : map projection types enumerations
' Public Enum peOBJ_MAPSRC_PJNPROPS
' Private Type ctProjParams                                                              : the parameters of a projection : central meridian, origin, standard parallels, eccentricity
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  GetLabel                      (ByVal eCode As peOBJ_MAPSRC_PJNTYPES) _
'                                                                             As String : localized label of a projection code
' Public  GetConservedProperty          (ByVal eCode As peOBJ_MAPSRC_PJNTYPES) _
'                                                              As peOBJ_MAPSRC_PJNPROPS : the property a projection conserves
' Public  GetPropertyLabel              (ByVal eProperty As peOBJ_MAPSRC_PJNPROPS) _
'                                                                             As String : localized label of a conserved property
' Public  GetPresetParams               (ByVal eProj As peOBJ_MAPSRC_PJNTYPES, _
'                                        ByRef dblLon0 As Double, _
'                                        ByRef dblLat0 As Double, _
'                                        ByRef dblLat1 As Double, _
'                                        ByRef dblLat2 As Double, _
'                                        ByRef dblEcc2 As Double)                       : the preset parameters of a projection (ByRef)
' Public  ProjectPoint                  (ByVal dblLat As Double, _
'                                        ByVal dblLong As Double, _
'                                        ByVal eProjectionCode As peOBJ_MAPSRC_PJNTYPES, _
'                                        ByVal dblLon0 As Double, _
'                                        ByVal dblLat0 As Double, _
'                                        ByVal dblLat1 As Double, _
'                                        ByVal dblLat2 As Double, _
'                                        ByVal dblEcc2 As Double, _
'                                        ByRef dblX As Double, _
'                                        ByRef dblY As Double, _
'                                        Optional ByRef bVisible As Boolean)            : forward projection : lat / long degrees -> planar x / y
' Public  GetBackFrameGeometry          (ByVal eCode As peOBJ_MAPSRC_PJNTYPES, _
'                                        Optional ByVal sProj4 As String = vbNullString) _
'                                                              As peOBJ_MTYPES_BGSGEOMS : default background frame geometry of a projection
' Private GetProjectionParams           (ByVal eProj As peOBJ_MAPSRC_PJNTYPES) _
'                                                                        As ctProjParams : the parameter presets of a projection code
' Public  GetProjectionCodeFromProj4    (ByVal sInfo As String) _
'                                                              As peOBJ_MAPSRC_PJNTYPES : the projection code of a mapshaper -info output (+proj=)
' Private RobinsonFactors               (ByVal dblAbsLat As Double, _
'                                        ByRef dblXFactor As Double, _
'                                        ByRef dblYFactor As Double)                    : Robinson X / Y factors at a latitude (interpolated table)
' Private LccIsoParams                  (ByVal dblLatRad As Double, _
'                                        ByVal dblEcc2 As Double, _
'                                        ByRef dblT As Double, _
'                                        ByRef dblM As Double)                          : Lambert conformal conic t and m at a latitude
' Private AuthalicQ                     (ByVal dblLatRad As Double, _
'                                        ByVal dblEcc2 As Double) As Double             : authalic q at a latitude (Albers, LAEA)
' Private NormalizedLonDelta            (ByVal dblDeltaDeg As Double) As Double         : a longitude difference brought back into (-180, 180]
' Private ArcSin                        (ByVal dblX As Double) As Double                : arcsine, clamped to [-1, 1]
'--------------------------------------


Option Explicit


'----- Class types
'-- Projection parameters (degrees ; fields unused by a projection are ignored)
Private Type ctProjParams
    Lon0                                As Double    'central meridian
    Lat0                                As Double    'latitude of origin / centre
    Lat1                                As Double    'standard parallel 1
    Lat2                                As Double    'standard parallel 2
    Ecc2                                As Double    'eccentricity squared (0 = sphere)
End Type


'----------------------------------------------------------
' Public enumerations
'----------------------------------------------------------

' Map source projection types

'               Conformal       Equal-area      Other
'Cylindrical    Web Mercator    -               Equirectangular
'Pseudo-cyl.    -               Mollweide       Robinson
'Conic          Lambert         Albers          -
'Azimuthal      -               LAEA            Orthographic

Public Enum peOBJ_MAPSRC_PJNTYPES
    peOBJ_MAPSRC_PJNTYPE_VOID
    peOBJ_MAPSRC_PJNTYPE_EQUIRECTANGULAR
    peOBJ_MAPSRC_PJNTYPE_ROBINSON
    peOBJ_MAPSRC_PJNTYPE_ORTHOGRAPHIC
    peOBJ_MAPSRC_PJNTYPE_CONICOFLAMBERT
    peOBJ_MAPSRC_PJNTYPE_WEBMERCATOR
    peOBJ_MAPSRC_PJNTYPE_ALBERS
    peOBJ_MAPSRC_PJNTYPE_LAEA
    peOBJ_MAPSRC_PJNTYPE_MOLLWEIDE
End Enum


'-- The property a type of projection conserves
'   Level 1 of the projection selector tree in ufMapsInfos
Public Enum peOBJ_MAPSRC_PJNPROPS
    peOBJ_MAPSRC_PJNPROP_CONFORMAL = 1 '1-based so that 0 is never a valid property
    peOBJ_MAPSRC_PJNPROP_EQUALAREA
    peOBJ_MAPSRC_PJNPROP_OTHER
End Enum


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Localized display label of a projection code ("" if unknown).
'-- Invoked       : mxMapSourceSheet>GetSettingsProjectionType ; mxMapsSvgImport>ApplySvgGeoreferencing ;
'                   ufMapsInfos>PopulateProjectionTree ; ufSourceGeoreferencing>EvaluateInfo
'-- Args          : eCode = the projection code
'-- Returns       : the localized label
'----------------------------------------------------------
Public Function GetLabel(ByVal eCode As peOBJ_MAPSRC_PJNTYPES) As String

    On Error GoTo ErrH:

Dim sKey As String
    Select Case eCode
        Case peOBJ_MAPSRC_PJNTYPE_EQUIRECTANGULAR: sKey = "PJT_PROJTYPS_OBJ_LBEL_EQUIRECT"
        Case peOBJ_MAPSRC_PJNTYPE_ROBINSON:        sKey = "PJT_PROJTYPS_OBJ_LBEL_ROBINSON"
        Case peOBJ_MAPSRC_PJNTYPE_WEBMERCATOR:     sKey = "PJT_PROJTYPS_OBJ_LBEL_WEBMERC"
        Case peOBJ_MAPSRC_PJNTYPE_CONICOFLAMBERT:  sKey = "PJT_PROJTYPS_OBJ_LBEL_LAMBERT"
        Case peOBJ_MAPSRC_PJNTYPE_ALBERS:          sKey = "PJT_PROJTYPS_OBJ_LBEL_ALBERS"
        Case peOBJ_MAPSRC_PJNTYPE_LAEA:            sKey = "PJT_PROJTYPS_OBJ_LBEL_LAEA"
        Case peOBJ_MAPSRC_PJNTYPE_ORTHOGRAPHIC:    sKey = "PJT_PROJTYPS_OBJ_LBEL_ORTHO"
        Case peOBJ_MAPSRC_PJNTYPE_MOLLWEIDE:       sKey = "PJT_PROJTYPS_OBJ_LBEL_MOLLWEIDE"
        Case Else: Exit Function
    End Select
    GetLabel = ThisWorkbook.Maps.MapsLocalizer.GetText(sKey)

    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsProjections.GetLabel", Err.Description, Erl
End Function

'----------------------------------------------------------
'-- Purpose       : The property a projection conserves - the column of the class-header table
'-- Prerequisites : none
'-- Invoked       : ufMapsInfos>PopulateProjectionTree
'-- Args          : eCode - the projection code
'-- Returns       : the conserved property ; other for anything unlisted
'-- N.B           : this function is the class-header table, in executable form. Adding a
'                   projection means touching GetLabel and this Select Case -
'                   the two together are where the projection catalogue is declared
'----------------------------------------------------------
Public Function GetConservedProperty(ByVal eCode As peOBJ_MAPSRC_PJNTYPES) As peOBJ_MAPSRC_PJNPROPS

    On Error GoTo ErrH:

    Select Case eCode
        Case peOBJ_MAPSRC_PJNTYPE_WEBMERCATOR, peOBJ_MAPSRC_PJNTYPE_CONICOFLAMBERT
            GetConservedProperty = peOBJ_MAPSRC_PJNPROP_CONFORMAL
        Case peOBJ_MAPSRC_PJNTYPE_MOLLWEIDE, peOBJ_MAPSRC_PJNTYPE_ALBERS, _
             peOBJ_MAPSRC_PJNTYPE_LAEA
            GetConservedProperty = peOBJ_MAPSRC_PJNPROP_EQUALAREA
        Case Else
            GetConservedProperty = peOBJ_MAPSRC_PJNPROP_OTHER
    End Select

    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsProjections.GetConservedProperty", Err.Description, Erl
End Function

'----------------------------------------------------------
'-- Purpose       : Localized display label of a conserved property ("" if unknown)
'-- Prerequisites : none
'-- Invoked       : ufMapsInfos>PopulateProjectionTree
'-- Args          : eProperty - the conserved property
'-- Returns       : the localized label
'----------------------------------------------------------
Public Function GetPropertyLabel(ByVal eProperty As peOBJ_MAPSRC_PJNPROPS) As String

    On Error GoTo ErrH:

Dim sKey As String
    Select Case eProperty
        Case peOBJ_MAPSRC_PJNPROP_CONFORMAL: sKey = "PJT_PROJPROP_OBJ_LBEL_CONFORMAL"
        Case peOBJ_MAPSRC_PJNPROP_EQUALAREA: sKey = "PJT_PROJPROP_OBJ_LBEL_EQUALAREA"
        Case peOBJ_MAPSRC_PJNPROP_OTHER:     sKey = "PJT_PROJPROP_OBJ_LBEL_OTHER"
        Case Else: Exit Function
    End Select
    GetPropertyLabel = ThisWorkbook.Maps.MapsLocalizer.GetText(sKey)

    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsProjections.GetPropertyLabel", Err.Description, Erl
End Function

'----------------------------------------------------------
'-- Purpose       : The preset parameters of a projection, returned through the ByRef arguments
'-- Prerequisites : none
'-- Invoked       : mxGeoCodedShapes>DrawGCShape
'-- Args          : eProj   - the projection
'                   dblLon0, dblLat0, dblLat1, dblLat2, dblEcc2 - [out] the projection parameters
'----------------------------------------------------------
Public Sub GetPresetParams(ByVal eProj As peOBJ_MAPSRC_PJNTYPES, _
        ByRef dblLon0 As Double, ByRef dblLat0 As Double, _
        ByRef dblLat1 As Double, ByRef dblLat2 As Double, ByRef dblEcc2 As Double)
    On Error GoTo ErrH:
    Dim pp As ctProjParams
    pp = GetProjectionParams(eProj)
    dblLon0 = pp.Lon0: dblLat0 = pp.Lat0: dblLat1 = pp.Lat1: dblLat2 = pp.Lat2: dblEcc2 = pp.Ecc2
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsProjections.GetPresetParams", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Forward map projection (lat/long degrees -> planar x/y, arbitrary
'                   units). Only relative positions matter : DrawGCShape rescales via the
'                   projected bounding box, so unit scale and offset cancel. Adding a
'                   projection = adding a Case here.
'-- Prerequisites : none
'-- Invoked       : mxGeoCodedShapes>DrawGCShape
'-- Args          : dblLat, dblLong - degrees ; eProjectionCode - projection ; dblX, dblY - out
'                   bVisible - out, False when the point lies on the hidden hemisphere of an
'                   azimuthal projection. Optional, and True by default : a caller that does not
'                   ask keeps the previous behaviour exactly
'----------------------------------------------------------
Public Sub ProjectPoint(ByVal dblLat As Double, ByVal dblLong As Double, _
                         ByVal eProjectionCode As peOBJ_MAPSRC_PJNTYPES, _
                         ByVal dblLon0 As Double, ByVal dblLat0 As Double, _
                         ByVal dblLat1 As Double, ByVal dblLat2 As Double, ByVal dblEcc2 As Double, _
                         ByRef dblX As Double, ByRef dblY As Double, _
                         Optional ByRef bVisible As Boolean)
                         
    On Error GoTo ErrH:

Const PI            As Double = 3.14159265358979
Const dblRAD        As Double = PI / 180
Const dblMERCLATMAX As Double = 85.05112878          'Web Mercator latitude clamp
Dim dblRX           As Double, dblRY As Double       'Robinson factors
Dim dblT1           As Double, dblM1 As Double, dblT2 As Double, dblM2 As Double, dblTp As Double, dblMp As Double
Dim dblN            As Double, dblFF As Double, dblRho As Double, dblTheta As Double   'conic (Lambert / Albers)
Dim dblQ1           As Double, dblQ2 As Double, dblQ As Double, dblQp As Double, dblCC As Double   'authalic (Albers / LAEA)
Dim dblT0           As Double, dblM0 As Double, dblRho0 As Double, dblQ0 As Double      'conic : rho0 a lat_0 (origine de fausse-abscisse Nord)
Dim dblB0           As Double, dblB As Double, dblDLam As Double, dblKk As Double       'azimuthal (LAEA / orthographic)
Dim dblTh           As Double, k As Long                                                'Mollweide
Dim dblDLon         As Double                                                           'normalised longitude difference

Dim pp As ctProjParams
pp.Lon0 = dblLon0: pp.Lat0 = dblLat0: pp.Lat1 = dblLat1: pp.Lat2 = dblLat2: pp.Ecc2 = dblEcc2

'---- the longitude difference, wrapped into a turn once for all : every Case below reads it
    dblDLon = NormalizedLonDelta(dblLong - pp.Lon0)

'---- visible unless an azimuthal projection says otherwise
    bVisible = True

    Select Case eProjectionCode

        Case peOBJ_MAPSRC_PJNTYPE_EQUIRECTANGULAR
        '-- N.B : pp.Lon0 is not used here. Correct for +proj=longlat centred on zero, which is
        '   what the two sources in the catalogue carry ; to be revisited the day one declares a
        '   non-zero central meridian
            dblX = dblLong
            dblY = dblLat

        Case peOBJ_MAPSRC_PJNTYPE_WEBMERCATOR
            If dblLat > dblMERCLATMAX Then dblLat = dblMERCLATMAX
            If dblLat < -dblMERCLATMAX Then dblLat = -dblMERCLATMAX
        '-- was "dblX = dblX = ..." : VBA reads the second "=" as a comparison, so dblX held 0 or
        '   -1. Never caught because no source carries code 5 - a code never executed is a code
        '   never tested
            dblX = dblDLon * dblRAD                           'aligned on the -info frame (lon_0 = 0 for EPSG:3857)
            dblY = Log(Tan(PI / 4 + dblLat * dblRAD / 2))     'VBA Log() = natural log

        Case peOBJ_MAPSRC_PJNTYPE_ROBINSON
            RobinsonFactors Abs(dblLat), dblRX, dblRY
            dblX = 0.8487 * dblRX * dblDLon * dblRAD               'FXC + degrees->radians -> output in metres/R
            dblY = 1.3523 * dblRY * Sgn(dblLat)                    'FYC
            
        Case peOBJ_MAPSRC_PJNTYPE_CONICOFLAMBERT             'Lambert conformal conic (Ecc2=0 -> spherical)
            LccIsoParams pp.Lat1 * dblRAD, pp.Ecc2, dblT1, dblM1
            LccIsoParams pp.Lat2 * dblRAD, pp.Ecc2, dblT2, dblM2
            LccIsoParams dblLat * dblRAD, pp.Ecc2, dblTp, dblMp
            If pp.Lat1 = pp.Lat2 Then
                dblN = Sin(pp.Lat1 * dblRAD)
            Else
                dblN = (Log(dblM1) - Log(dblM2)) / (Log(dblT1) - Log(dblT2))
            End If
            dblFF = dblM1 / (dblN * dblT1 ^ dblN)
            dblRho = dblFF * dblTp ^ dblN
            LccIsoParams pp.Lat0 * dblRAD, pp.Ecc2, dblT0, dblM0    'rho0 = radius at the latitude of origin
            dblRho0 = dblFF * dblT0 ^ dblN
            dblTheta = dblN * dblDLon * dblRAD
            dblX = dblRho * Sin(dblTheta)
            dblY = dblRho0 - dblRho * Cos(dblTheta)          'rho0 included : same frame as the projected bounds of mapshaper

        Case peOBJ_MAPSRC_PJNTYPE_ALBERS                     'Albers equal-area conic (Ecc2=0 -> spherical)
            dblM1 = Cos(pp.Lat1 * dblRAD) / Sqr(1 - pp.Ecc2 * Sin(pp.Lat1 * dblRAD) ^ 2)
            dblM2 = Cos(pp.Lat2 * dblRAD) / Sqr(1 - pp.Ecc2 * Sin(pp.Lat2 * dblRAD) ^ 2)
            dblQ1 = AuthalicQ(pp.Lat1 * dblRAD, pp.Ecc2)
            dblQ2 = AuthalicQ(pp.Lat2 * dblRAD, pp.Ecc2)
            dblQ = AuthalicQ(dblLat * dblRAD, pp.Ecc2)
            If pp.Lat1 = pp.Lat2 Then
                dblN = Sin(pp.Lat1 * dblRAD)
            Else
                dblN = (dblM1 * dblM1 - dblM2 * dblM2) / (dblQ2 - dblQ1)
            End If
            dblCC = dblM1 * dblM1 + dblN * dblQ1
            dblRho = Sqr(dblCC - dblN * dblQ) / dblN
            dblQ0 = AuthalicQ(pp.Lat0 * dblRAD, pp.Ecc2)      'for rho0, at the latitude of origin
            dblRho0 = Sqr(dblCC - dblN * dblQ0) / dblN
            dblTheta = dblN * dblDLon * dblRAD
            dblX = dblRho * Sin(dblTheta)
            dblY = dblRho0 - dblRho * Cos(dblTheta)          'rho0 included

        Case peOBJ_MAPSRC_PJNTYPE_LAEA                       'Lambert azimuthal equal-area (Ecc2=0 -> spherical)
            dblQp = AuthalicQ(PI / 2, pp.Ecc2)
            dblB0 = ArcSin(AuthalicQ(pp.Lat0 * dblRAD, pp.Ecc2) / dblQp)
            dblB = ArcSin(AuthalicQ(dblLat * dblRAD, pp.Ecc2) / dblQp)
            dblDLam = dblDLon * dblRAD
            dblKk = 1 + Sin(dblB0) * Sin(dblB) + Cos(dblB0) * Cos(dblB) * Cos(dblDLam)
            If dblKk < 0.000001 Then dblKk = 0.000001        'antipode guard
            dblKk = Sqr(2 / dblKk)
            dblX = dblKk * Cos(dblB) * Sin(dblDLam)
            dblY = dblKk * (Cos(dblB0) * Sin(dblB) - Sin(dblB0) * Cos(dblB) * Cos(dblDLam))

        Case peOBJ_MAPSRC_PJNTYPE_ORTHOGRAPHIC              'azimuthal perspective (spherical), centre Lat0/Lon0
            dblDLam = dblDLon * dblRAD
            dblB0 = pp.Lat0 * dblRAD
            dblB = dblLat * dblRAD
        '-- limb test : cos c < 0 puts the point on the hidden hemisphere. Without it the formulas
        '   below still return a coordinate - the mirror ghost of the point, plotted on the visible
        '   disk (Sydney on WD3). Every orthographic view hides half the globe, so this is ordinary
        '   data and not a fault : the caller is told, and the caller decides
            If Sin(dblB0) * Sin(dblB) + Cos(dblB0) * Cos(dblB) * Cos(dblDLam) < 0 Then bVisible = False
            dblX = Cos(dblB) * Sin(dblDLam)
            dblY = Cos(dblB0) * Sin(dblB) - Sin(dblB0) * Cos(dblB) * Cos(dblDLam)

        Case peOBJ_MAPSRC_PJNTYPE_MOLLWEIDE                 'pseudocylindrical equal-area (spherical)
            If Abs(dblLat) >= 89.9 Then
                dblTh = Sgn(dblLat) * PI / 2
            Else
                dblTh = dblLat * dblRAD                       'Newton : 2*th + sin(2*th) = PI*sin(lat)
                For k = 1 To 8
                    dblKk = 2 + 2 * Cos(2 * dblTh)
                    If Abs(dblKk) < 0.000001 Then Exit For
                    dblTh = dblTh - (2 * dblTh + Sin(2 * dblTh) - PI * Sin(dblLat * dblRAD)) / dblKk
                Next k
            End If
            dblX = (2 * Sqr(2) / PI) * dblDLon * dblRAD * Cos(dblTh)
            dblY = Sqr(2) * Sin(dblTh)

        Case Else
            Err.Raise peERR_ERRHDL_CODENBR_PROJECTIONNOTIMPLEMENTED, "mxMapsProjections.ProjectPoint", _
                "Projection non implementee : " & eProjectionCode

    End Select

    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsProjections.ProjectPoint", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : The default background frame geometry of a projection : an ellipse for curved
'                   outlines (Mollweide / Robinson oval, orthographic circle through a square
'                   viewBox), a rectangle otherwise
'-- Prerequisites : none
'-- Invoked       : mxMapsSvgImport>ApplySvgGeoreferencing
'-- Args          : eCode  - the projection
'                   sProj4 - its proj4 string, read for a LAEA only
'-- Returns       : the frame geometry
'----------------------------------------------------------
Public Function GetBackFrameGeometry(ByVal eCode As peOBJ_MAPSRC_PJNTYPES, _
                                     Optional ByVal sProj4 As String = vbNullString) As peOBJ_MTYPES_BGSGEOMS
    On Error GoTo ErrH:

Dim lPos    As Long
Dim dblLat0 As Double

    Select Case eCode
        Case peOBJ_MAPSRC_PJNTYPE_ROBINSON, peOBJ_MAPSRC_PJNTYPE_MOLLWEIDE, peOBJ_MAPSRC_PJNTYPE_ORTHOGRAPHIC
            GetBackFrameGeometry = peOBJ_MTYPES_BGSFRAMEGEOM_ELLIPSE

        Case peOBJ_MAPSRC_PJNTYPE_LAEA
        '-- a LAEA is circular when polar - a hemispheric view whose limb is a parallel - and
        '   rectangular when regional : EPSG:3035, the Europe base map, is a rectangle. The
        '   projection code cannot tell the two apart, only lat_0 can - hence the optional proj4,
        '   and the rectangle kept as the default when none is passed
            GetBackFrameGeometry = peOBJ_MTYPES_BGSFRAMEGEOM_RECTANGLE
            lPos = InStr(1, sProj4, "+lat_0=", vbTextCompare)
            If lPos > 0 Then
                dblLat0 = Val(Mid$(sProj4, lPos + Len("+lat_0=")))   'Val : "." decimal, locale-proof
                If Abs(Abs(dblLat0) - 90) < 0.001 Then _
                    GetBackFrameGeometry = peOBJ_MTYPES_BGSFRAMEGEOM_ELLIPSE
            End If

        Case Else
            GetBackFrameGeometry = peOBJ_MTYPES_BGSFRAMEGEOM_RECTANGLE
    End Select

    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsProjections.GetBackFrameGeometry", Err.Description, Erl
End Function

'----------------------------------------------------------
'-- Purpose       : Projection parameters (presets) for a projection code. Central
'                   meridian defaults to 0 ; Lambert carries the France (Lambert-93) preset.
'                   These may later be overridden from the source settings.
'-- Prerequisites : none
'-- Invoked       : Me>GetPresetParams
'-- Args          : eProj - projection code
'-- Returns       : the projection parameters (degrees)
'----------------------------------------------------------
Private Function GetProjectionParams(ByVal eProj As peOBJ_MAPSRC_PJNTYPES) As ctProjParams

    On Error GoTo ErrH:

Dim pp As ctProjParams   'all fields default to 0 (Lon0 = 0 = Greenwich)

    Select Case eProj
        Case peOBJ_MAPSRC_PJNTYPE_CONICOFLAMBERT
            pp.Lon0 = 3: pp.Lat0 = 46.5: pp.Lat1 = 44: pp.Lat2 = 49       'Lambert-93 (RGF93, France metro)
            pp.Ecc2 = 0.0066943800229                                     'GRS80 (set 0 for spherical)
        Case peOBJ_MAPSRC_PJNTYPE_ALBERS
            pp.Lon0 = -96: pp.Lat0 = 23: pp.Lat1 = 29.5: pp.Lat2 = 45.5   'US Contiguous Albers (EPSG:5070) - example preset
            pp.Ecc2 = 0.0066943800229
        Case peOBJ_MAPSRC_PJNTYPE_LAEA
            pp.Lon0 = 10: pp.Lat0 = 52                                    'ETRS89-LAEA Europe (EPSG:3035, Eurostat)
            pp.Ecc2 = 0.0066943800229
            Case peOBJ_MAPSRC_PJNTYPE_ORTHOGRAPHIC
            pp.Lon0 = 0: pp.Lat0 = 0                                      'globe centre - must match mapshaper +lon_0/+lat_0
        Case peOBJ_MAPSRC_PJNTYPE_MOLLWEIDE
            pp.Lon0 = 0                                                   'central meridian
    End Select

    GetProjectionParams = pp

    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsProjections.GetProjectionParams", Err.Description, Erl
End Function

'----------------------------------------------------------
'-- Purpose       : The projection code read from a mapshaper "-info" output (its +proj= value)
'-- Prerequisites : none
'-- Invoked       : mxMapsSvgImport>ApplySvgGeoreferencing ; ufSourceGeoreferencing>EvaluateInfo
'-- Args          : sInfo - the "-info" text
'-- Returns       : the projection code ; peOBJ_MAPSRC_PJNTYPE_VOID when none matches
'----------------------------------------------------------
Public Function GetProjectionCodeFromProj4(ByVal sInfo As String) As peOBJ_MAPSRC_PJNTYPES
    Select Case True
        Case InStr(1, sInfo, "+proj=laea", vbTextCompare) > 0:  GetProjectionCodeFromProj4 = peOBJ_MAPSRC_PJNTYPE_LAEA
        Case InStr(1, sInfo, "+proj=lcc", vbTextCompare) > 0:   GetProjectionCodeFromProj4 = peOBJ_MAPSRC_PJNTYPE_CONICOFLAMBERT
        Case InStr(1, sInfo, "+proj=aea", vbTextCompare) > 0:   GetProjectionCodeFromProj4 = peOBJ_MAPSRC_PJNTYPE_ALBERS
        Case InStr(1, sInfo, "+proj=merc", vbTextCompare) > 0:  GetProjectionCodeFromProj4 = peOBJ_MAPSRC_PJNTYPE_WEBMERCATOR
        Case InStr(1, sInfo, "+proj=robin", vbTextCompare) > 0: GetProjectionCodeFromProj4 = peOBJ_MAPSRC_PJNTYPE_ROBINSON
        Case InStr(1, sInfo, "+proj=moll", vbTextCompare) > 0:  GetProjectionCodeFromProj4 = peOBJ_MAPSRC_PJNTYPE_MOLLWEIDE
        Case InStr(1, sInfo, "+proj=ortho", vbTextCompare) > 0: GetProjectionCodeFromProj4 = peOBJ_MAPSRC_PJNTYPE_ORTHOGRAPHIC
        Case InStr(1, sInfo, "+proj=eqc", vbTextCompare) > 0, _
             InStr(1, sInfo, "+proj=longlat", vbTextCompare) > 0: GetProjectionCodeFromProj4 = peOBJ_MAPSRC_PJNTYPE_EQUIRECTANGULAR
        Case Else: GetProjectionCodeFromProj4 = peOBJ_MAPSRC_PJNTYPE_VOID
    End Select
End Function

'----------------------------------------------------------
'-- Purpose       : Robinson factors at a latitude : parallel length (X) and distance
'                   from equator (Y), from the standard 5-deg table, linearly interpolated.
'-- N.B           : mapshaper interpolates the same table with cubic coefficients (proj4) ; the
'                   linear/cubic residual stays under half a pixel on a world map, so the 152 proj4
'                   coefficients are not transcribed
'-- Prerequisites : none
'-- Invoked       : Me>ProjectPoint
'-- Args          : dblAbsLat - |latitude| degrees ; dblXFactor, dblYFactor - out
'----------------------------------------------------------
Private Sub RobinsonFactors(ByVal dblAbsLat As Double, _
                            ByRef dblXFactor As Double, ByRef dblYFactor As Double)

    On Error GoTo ErrH:

Static bInit          As Boolean
Static adblX(0 To 18) As Double, adblY(0 To 18) As Double
Dim dblT              As Double
Dim lIdx              As Long

    If Not bInit Then
        '-- standard Robinson table, latitude 0..90 by 5 deg
        adblX(0) = 1#:      adblY(0) = 0#
        adblX(1) = 0.9986:  adblY(1) = 0.062
        adblX(2) = 0.9954:  adblY(2) = 0.124
        adblX(3) = 0.99:    adblY(3) = 0.186
        adblX(4) = 0.9822:  adblY(4) = 0.248
        adblX(5) = 0.973:   adblY(5) = 0.31
        adblX(6) = 0.96:    adblY(6) = 0.372
        adblX(7) = 0.9427:  adblY(7) = 0.434
        adblX(8) = 0.9216:  adblY(8) = 0.4958
        adblX(9) = 0.8962:  adblY(9) = 0.5571
        adblX(10) = 0.8679: adblY(10) = 0.6176
        adblX(11) = 0.835:  adblY(11) = 0.6769
        adblX(12) = 0.7986: adblY(12) = 0.7346
        adblX(13) = 0.7597: adblY(13) = 0.7903
        adblX(14) = 0.7186: adblY(14) = 0.8435
        adblX(15) = 0.6732: adblY(15) = 0.8936
        adblX(16) = 0.6213: adblY(16) = 0.9394
        adblX(17) = 0.5722: adblY(17) = 0.9761
        adblX(18) = 0.5322: adblY(18) = 1#
        bInit = True
    End If

    If dblAbsLat >= 90 Then
        dblXFactor = adblX(18): dblYFactor = adblY(18): Exit Sub   'clamp at pole (avoids index 19)
    End If
    dblT = dblAbsLat / 5
    lIdx = Int(dblT)
    dblT = dblT - lIdx
    dblXFactor = adblX(lIdx) + (adblX(lIdx + 1) - adblX(lIdx)) * dblT
    dblYFactor = adblY(lIdx) + (adblY(lIdx + 1) - adblY(lIdx)) * dblT

    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsProjections.RobinsonFactors", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Lambert conformal conic parameters at a latitude : t (isometric) and
'                   m (parallel scale). Ellipsoidal ; Ecc2 = 0 gives the spherical case.
'-- Prerequisites : none
'-- Invoked       : Me>ProjectPoint
'-- Args          : dblLatRad - latitude (radians) ; dblEcc2 - eccentricity squared ;
'                   dblT, dblM - out
'----------------------------------------------------------
Private Sub LccIsoParams(ByVal dblLatRad As Double, ByVal dblEcc2 As Double, _
                         ByRef dblT As Double, ByRef dblM As Double)

    On Error GoTo ErrH:

Const PI      As Double = 3.14159265358979
Const dblLIM  As Double = 1.5690509               '89.9 deg (pole guard)
Dim dblE      As Double, dblES As Double, dblSinLat As Double

    If dblLatRad > dblLIM Then dblLatRad = dblLIM
    If dblLatRad < -dblLIM Then dblLatRad = -dblLIM

    dblSinLat = Sin(dblLatRad)
    dblE = Sqr(dblEcc2)
    dblES = dblE * dblSinLat
    dblT = Tan(PI / 4 - dblLatRad / 2) / ((1 - dblES) / (1 + dblES)) ^ (dblE / 2)
    dblM = Cos(dblLatRad) / Sqr(1 - dblEcc2 * dblSinLat * dblSinLat)

    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsProjections.LccIsoParams", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Authalic q at a latitude (equal-area auxiliary). Ellipsoidal ;
'                   Ecc2 = 0 gives 2*sin(lat). Shared by Albers and LAEA.
'-- Invoked       : Me>ProjectPoint
'----------------------------------------------------------
Private Function AuthalicQ(ByVal dblLatRad As Double, ByVal dblEcc2 As Double) As Double

    On Error GoTo ErrH:

Dim dblE As Double, dblS As Double

    dblS = Sin(dblLatRad)
    If dblEcc2 <= 0 Then
        AuthalicQ = 2 * dblS                                           'sphere
    Else
        dblE = Sqr(dblEcc2)
        AuthalicQ = (1 - dblEcc2) * (dblS / (1 - dblEcc2 * dblS * dblS) _
                    - (1 / (2 * dblE)) * Log((1 - dblE * dblS) / (1 + dblE * dblS)))
    End If

    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsProjections.AuthalicQ", Err.Description, Erl
End Function

'----------------------------------------------------------
'-- Purpose       : A longitude difference brought back into (-180, 180]
'-- Prerequisites : none
'-- Invoked       : Me>ProjectPoint
'-- Args          : dblDeltaDeg - the raw difference, degrees
'-- Returns       : the equivalent difference within one turn
'-- N.B           : without it, a map whose central meridian is not zero would push the far side of the
'                   globe out of the frame instead of wrapping it, as for any view centred on the Pacific
'-- N.B           : Int(), never Fix() : VBA's Int rounds toward minus infinity, which is what
'                   makes the formula work on negative differences
'----------------------------------------------------------
Private Function NormalizedLonDelta(ByVal dblDeltaDeg As Double) As Double
    NormalizedLonDelta = dblDeltaDeg - 360# * Int((dblDeltaDeg + 180#) / 360#)
End Function

'----------------------------------------------------------
'-- Purpose       : Arcsine (VBA has only Atn) ; clamped to [-1,1].
'-- Invoked       : Me>ProjectPoint
'----------------------------------------------------------
Private Function ArcSin(ByVal dblX As Double) As Double

    On Error GoTo ErrH:

Const PI As Double = 3.14159265358979

    If dblX >= 1 Then
        ArcSin = PI / 2
    ElseIf dblX <= -1 Then
        ArcSin = -PI / 2
    Else
        ArcSin = Atn(dblX / Sqr(1 - dblX * dblX))
    End If

    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsProjections.ArcSin", Err.Description, Erl
End Function



