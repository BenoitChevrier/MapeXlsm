Attribute VB_Name = "Documentation"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Module name   :   Documentation
' Purpose       :   Developer documentation ; use xdevUfDocumentation for easy reading
'                   User documentation is available in the UserDoc worksheet through ufUserDocumentation
' Depends on    :   None
'
'------------------------------------------------------------------------------


'----------------------------------------------------------
'
' Design - 1. Logical structures
'
'----------------------------------------------------------

'@d#1. Logical structures / 1.00 Maps as classification : key concepts (sectors, levels, code spaces, groups, taxonomy)
'@d
'@d WAYS OF REPRESENTING SECTORS
'@d   A drawn map is a representation of geographical units called ~sectors~ in MapeXlsm, defined in a map source,
'@d   classified according to the representativeness intention of this map.
'@d   Four mechanisms classify sectors in MapeXlsm. Each answers a different question about a different object.
'@d   This topic maps them and their joints ; the detail lives in the topics cited.
'@d
'@d   Mechanism      What it classifies           The question it answers                     Topics
'@d   -----------    ---------------------------  ------------------------------------------  -----------
'@d   ~levels~       the sectors of one source    what contains what (municipality > dept.)   1.03
'@d   ~code spaces~  the code of a level, or of   what a code means ("BRA" : Brazil in ISO3,  1.023
'@d                  a groups-list key column     Brandenburg among the German Laender)
'@d   ~groups~       a set of sectors of one map  which super-item a sector counts in         1.02 / 1.021
'@d   ~taxonomy~     the map sources (and the     where a map sits in the catalogue           1.022 / 1.026
'@d                  groups of groups lists)      of map sources
'@d
'@d   N.B: the color classes of 1.10 are not a classification of sectors : they bin values (by thresholds or by
'@d   categories) and consume groups (in the group coloring regime), they never define them.
'@d
'@d SECTORS BY LEVELS - containment inside a source
'@d   A source is a tree : each sector below level-1 points to its parent (ParentSectorParentedID).
'@d   The tree is encoded in the IDs : a parentedID chains the padded IDs of the ancestors, its own last,
'@d   and its length gives the level (see 4.02).
'@d   Levels are absolute : a fragment keeps the level numbers of its source (see 1.11).
'@d
'@d SECTORS BY CODE SPACES - what a code means
'@d   A sector's code is an ID given to a geographical sector within a code-space : in this project, it is
'@d   the SourceID in a map source. A code space is the external referential (ISO-3166-1-A3, NUTS...) that
'@d   a level's sourceIDs belong to - and, for a groups list, its key columns and optionally its GroupIDs.
'@d   Code spaces are the joint of the whole model : two mqp sources, or a map source and a groups list, are
'@d   linked by a shared code space - never by geometry.
'@d   To ensure map sources and/or groups lists can be linked together, code spaces are declared :
'@d     - by level in a map source (GetSettingsCodeSpaceOfLevel) ;
'@d     - by key column in a groups list (GroupsListCodeSpaces)
'@d   Optionally a code space can be given to the set of sectors' ID a group forms : e.g a list grouping
'@d   French municipalities into departments, whose GroupIDs are department codes.
'@d   An undeclared space matches nothing : a source or a list that declares nothing is paired with no list or
'@d   source. Declaring is the only way to pair.
'@d   What a space is - its label, issuer, code lengths, the space it nests in, and the sectors types it
'@d   codes on each territory - is held by the reference data (see 1.023) : a declaration the
'@d   dictionary does not know is refused at control. Which codes exist in a space is held by its code
'@d   list, when it has one (1.025) : a code the list never held is refused, a retired one reported.
'@d
'@d SECTORS BY GROUPS - super-items of a map
'@d   GROUPS
'@d   A group gathers sectors of a map into one named item, with an aggregated value, a color and a
'@d   legend swatch. It lives on the pseudo-level "0" and has no shape (see 1.02).
'@d   Where membership comes from :
'@d     STATIC   the source's own group column - soldered to its source ;
'@d     DYNAMIC  a groups list chosen at draw time - reusable across sources (see 1.021).
'@d   Membership is decided once, at level-1 - through the code space the list's key column shares with
'@d   the source's level 1 - then inherited downwards. One authority answers it for the drawing, the
'@d   tree and the groups collection alike : mxMapSourceSheet>GetNewMapGroupsBySourceID.
'@d   A list is offered only where it fits : same code space, and a GroupID width that fits the source (see 1.023).
'@d   GROUPS LISTS
'@d   A groups list holds sector keys, in one or several code spaces, and their groups. Each list
'@d   declares its mode : TAGS (independent labels, a sector may carry several, e.g. G20 and OECD ; a user
'@d   picks one group) or PARTITION (one group per sector ; a user takes the whole division or one group).
'@d   See 1.021.
'@d
'@d TAXONOMY - where a map sits in the catalogue of map sources
'@d   The taxonomy classifies map sources, not sectors. It is a tree of territories whose root level says which
'@d   geography applies - 1 Earth, 0 Other worlds - with the UN M49 geography below Earth (1.022).
'@d   A source carries one node of this tree ; a group of a groups list may carry one too.
'@d   That second link multiplies the offer : a sources group (source x groups list x group,
'@d   mxMapsTaxonomyCoverage) is filed under its group's node, so a world source with the M49 partition
'@d   also answers under Africa, as "World x Africa" (see 1.026). Picked in the catalogue, it pre-arms the
'@d   map-drawing wizard with the list and the group.
'@d
'@d HOW THEY ARTICULATE
'@d   levels      x code spaces : a code space is declared per level - a level is what a code space applies to.
'@d   levels      x groups      : two answers to one question. What nests is a level ; what does not is
'@d                               a groups list. Membership is decided at level-1 and inherited.
'@d   code spaces x groups      : a groups list meets a source only at level 1, through the space both
'@d                               declare ; the same test filters the offer (list combo, catalogue).
'@d   groups      x taxonomy    : a group's node files the pair <source, group> in the catalogue, so a
'@d                               part of a map is offered next to the maps.
'@d   groups      x colors     : the group level classifies the groups on their aggregated values ;
'@d                               the levels in the group regime paint their sectors with it (1.10).
'@d
'@d TWO TRAPS COMMON TO ALL
'@d   PADDED vs RAW     inside a drawned map, IDs are padded and positional ; every external classification
'@d                     (code spaces, groups lists, typed codes) holds raw codes. Crossing is an explicit conversion (see 4.02).
'@d   SAME KEY,         a GroupID does not belong to the sectors' namespace : on one source "AUT" is
'@d   TWO OBJECTS       the sector Austria and the group "other countries". A lookup or a key
'@d                     replacement filters on the object or text type ; a GroupID never migrates with
'@d                     the sectors (4.03).


'@d#1. Logical structures / 1.01 Object model hierarchy
'@d
'@d PRINCIPLE
'@d   The whole object model is a composition tree rooted at ThisWorkbook : each class is
'@d   held as an instance member of its parent (real ownership, not a mere classification).
'@d   Every class states its own path in its header `Hierarchy :` line ; the Reference tree
'@d   is built from those lines. A `[classified: ...]` tag marks an attachment that is not
'@d   parenthood (an interface, or an object created but not owned by the node it sits under).
'@d
'@d SPINE
'@d   ThisWorkbook
'@d   |--> mxAppEventsManager                                   (application-level events)
'@d   `--> mxMaps                                               (the maps collection / entry point)
'@d         |--> mxMapsSheets / mxMapsLocalizer / mxMapsTranslationAuthoring
'@d         |--> mxMapsLibraries > mxMapsLibrary                (the map-source libraries, see 2.09)
'@d         |--> mxMapsSourcesSearch / mxMapsTaxonomyCoverage   (the catalogue, see 1.026)
'@d         |--> mxMapsTaxonomySheet / mxMapsGroupsListSheet    (see 1.022 / 1.021)
'@d         |--> mxMapsCodeSpacesSheet                          (the reference data, see 1.023)
'@d         |--> mxMapsCodeListsSheet                           (the code lists, see 1.025)
'@d         |--> mxMapsChartTypes / mxMapsPaperFormats / mxMapsProjections
'@d         |--> mxMapsSvgImport / mxMapsSvgPaths                (the SVG import chain, see 2.04)
'@d         |--> mxMapsDisplayUtils / mxMapsNumbersUtils
'@d         |--> mxMapsLicence / mxMapsInstallation              (see 4.12 / 2.10)
'@d         |--> SourceSheetForNewMap                           (mxMapSourceSheet : the wizard's scratch wrapper)
'@d         `--> mxMap                                          (one drawn map)
'@d
'@d   The mxMaps members above, mxMap and SourceSheetForNewMap aside, are services : one instance per session, created in
'@d   mxMaps>Class_Initialize. They hold no upward reference : a service reaches its siblings
'@d   through ThisWorkbook.Maps at call time. Most are stateless ; five keep a session cache
'@d   behind an explicit invalidation
'@d    - the library list (mxMapsLibraries>Refresh),
'@d    - the catalogue index (mxMapsSourcesSearch>Invalidate, see 1.026),
'@d    - the taxonomy coverage,
'@d    - the reference data (mxMapsCodeSpacesSheet>ClearCache, see 1.023),
'@d    - and the code lists (mxMapsCodeListsSheet>ClearCache, see 1.025).
'@d   One constraint follows : nothing reachable from mxMaps>Class_Initialize may read
'@d   ThisWorkbook.Maps - the backing field is only assigned once New returns, so such a read
'@d   fails at startup (or resurrects a second model if the getter is lazy). See 4.08.
'@d
'@d mxMap members (singletons of a single map)
'@d   Map logical structure
'@d   |--> mxSectors > mxSector                                     (source data model, three instances : see 1.03)
'@d   |--> mxSectorsGroups > mxSectorsGroup                         (see 1.02)
'@d   |--> mxLayers > mxLayer
'@d   Map's shapes collection
'@d   |--> mxMapShapes >* mxMapShape                                (see below map shapes)
'@d   Map's shapes processing
'@d   |--> mxSectorShapes > mxSectorShape                           (drawn sectors)
'@d   |--> mxBackgroundShapes > mxBackgroundShape
'@d   |--> mxGeoCodedShapes > mxGeoCodedShape
'@d   |--> mxLegendShapes > mxLegendShape                           (see 1.08)
'@d   Map's data and data shapes processing
'@d   |--> mxData
'@d   |--> mxDataShapeTypes > mxDataShapeType > mxDataShapeTypeToken
'@d   |--> mxDataShapes                                             (see below data shapes)
'@d   mxMap services
'@d   |--> mxMapIDsHandler                                          (Add-in IDs handler, see 4.02)
'@d   |--> mxMapDataSheet / mxMapSourceSheet / mxMapBackupSheet     (Excel sheets handlers)
'@d   |--> mxMapColoring                                            (the coloring policy, see 1.10)
'@d   |--> mxMapFormatter / mxMapLayout / mxMapShapesDrawer         (map drawing and formatting services)
'@d   `--> mxUForms > mxUForm                                       (see below UFORM events)
'@d
'@d MAP SHAPES
'@d   mxMapShapes
'@d   |--> mxMapShape  [classified: interface]  > mxMapShapeText
'@d   `--> mxMapShapesEventsWatch
'@d   mxMapShape is the shared drawn-shape interface :
'@d    InstanceUID / ShapeUID / BuiltInShapeObj / (the Excel Shape) / Placement / Visible / LayerID / Level / MapShapeText,
'@d    plus the actions: DisplayText / DisplayFill / Set-GetFillColor / DisplayLine / Set-GetLineColor /
'@d    Set-GetFontColor / Set-GetFontSize / GetLabelFromShapeID.
'@d    Concrete shapes hold an mxMapShape delegate and forward to it ; their public twins of the
'@d    interface members show no callers and are alive by polymorphism (see 1.031).
'@d   IMPLEMENTERS (Implements mxMapShape) :
'@d     mxSectorShape       drawn sector
'@d     mxBackgroundShape   background shape (frame / oceans / water / neighbour land)
'@d     mxGeoCodedShape     geocoded object (lat/long-placed oval)
'@d     mxLegendShape       one legend (msoGroup : title + swatch/label pairs)
'@d     mxDataShape         data shape (chart or label) - itself a 2nd-tier interface :
'@d                         mxDataShapeBarChart / mxDataShapePieChart /
'@d                         mxDataShapeCircleChart (bubble) / mxDataShapeLabel implement mxDataShape.
'@d
'@d DATA SHAPES (chart object graph)
'@d   mxDataShapes
'@d   |--> mxDataShapesFormatter
'@d   `--> mxDataShape   (base ; implementers : mxDataShapeBarChart / PieChart / CircleChart / Label)
'@d         `--> mxDataChart
'@d               |--> mxDataSeriesLabels > mxDataSeriesLabel
'@d               `--> mxDataSeriesCollection > mxDataSeries > mxDataSeriesPoints > mxDataSeriesPoint
'@d
'@d UFORM EVENTS (controllers under mxUForm)
'@d   mxUForm
'@d   |--> mxUfCtrlEventsBridge > mxUfActiveControlWatcher
'@d   |--> mxUfCtrlEventsHDataChoice / HFormatting2 / HGrpsModification / HReloadShpAttribs / HShapesVisibility (per-form handlers)
'@d   |--> mxUfCtrlEventsHandlerI       [classified: interface]
'@d   `--> mxUfCtrlEventsDispatcher     [classified: created locally, not owned]
'@d
'@d CLASSIFIED ATTACHMENTS (no parenthood)
'@d   mxMapShape               - the drawn-shape interface (sits under mxMapShapes by classification).
'@d   mxUfCtrlEventsHandlerI   - the per-form handler contract (interface).
'@d   mxUfCtrlEventsDispatcher - created as a local inside mxUForm, not held as a member.
'@d
'@d GENERIC COMPONENTS (outside the tree, detachable)
'@d   gpcTable / gpcSortableList (keyed tables and lists), gpcTreeView > gpcTreeNode / gpcTreeNodeUI
'@d   (the virtual tree, see 3.07), gpcDictionary (third-party code, credited in NOTICE)
'@d   fmodArraysFunctions / fmodFilesFunctions / fmodErrorsFunctions / fmodMessagesFunctions (function
'@d   modules).
'@d   Their headers cite only callers of their own family : everything else is "public API".


'@d#1. Logical structures / 1.02 Groups
'@d
'@d OVERVIEW
'@d   A group aggregates sectors into a named super-item.
'@d   Object model : mxSectorsGroups (collection) > mxSectorsGroup, held by mxMap.
'@d   Every map holds at least the default group ;
'@d   Main characteristics of mxSectorsGroup:
'@d     - Groups live on level "0", a pseudo-level : a group has no sector shape of its own.
'@d     - A group carries a GroupID, its member sectors, box geometry, an aggregated value per data
'@d       token and a PseudoDShpId - the pseudo shape ID under which Map>Data keys its values
'@d       (Map>Data is keyed by SourceID for sectors, by PseudoDShpId for groups).
'@d
'@d GROUPS DEFINITION
'@d   There are two ways of grouping sectors:
'@d   STATIC  : mxSectorsGroups>InitStatic reads the source's own group column (GroupField at
'@d             import). Soldered to its source, translated through the source's matrix, its
'@d             GroupIDs sharing the sectors' namespace. For more flexibility use dynamic grouping,
'@d             with a groups list in PARTITION mode (offers per-map choice, translation, coloring and legend).
'@d   DYNAMIC : mxSectorsGroups>InitDynamic reads a groups list chosen at draw time in ufMapChoice.
'@d             A groups list is a list of groups and of sectors by groups. It has two modes (TAGS / PARTITION),
'@d             and is translated through the list's own sheet (codename-prefixed with GrpT*).
'@d             See 1.021 for groups lists and their authoring.
'@d   mxMap>DrawMap routes on AreGroupsStatic according to source map settings.
'@d   If applicable, the chosen groups list is kept on mxMap>GrpsLstSheetCodeName, not on the map's source wrapper (see 3.11).
'@d
'@d MEMBERSHIP (decided once, inherited)
'@d   Membership is decided at level 1 only and inherited downwards, never from a deeper level's own code :
'@d   a composed tree key requires parent and child to be filed by the same criterion.
'@d   One authority answers "which group does this sector belong to" : mxMapSourceSheet>GetNewMapGroupsBySourceID
'@d   (SourceID -> padded GroupID), read alike by the drawing, the sectors tree and the groups collection.
'@d
'@d WHICH GROUPS A DYNAMIC MAP RETAINS  (the group picked in ufMapChoice ; for list modes : see 1.021)
'@d  TAGS list      : one group must be picked. Its members form the group ; every other sector of the map is out-of-group.
'@d  PARTITION list : the group combo offers "the whole division" first, then each group.
'@d                   - whole division : every group of the partition is retained, each sector
'@d                     in the group the list assigns it (unassigned sectors : out-of-group).
'@d                   - one group picked (a catalogue sources group such as "world x Africa") :
'@d                     that group only, the rest of the map out-of-group - as with a tag.
'@d  Rule, in GetNewMapGroupsBySourceID : a group of the list is retained when the list is a PARTITION and no group is picked,
'@d  or when it is the picked group. "Whole division" is simply an empty GroupID - the value that already routed the N-ary
'@d  branch ; no reserved value exists for it.
'@d
'@d MODIFICATION (mmodCustomRibbon>RCbGroupsModification picks the form, see 'workflow' 6.5)
'@d   The model has no group ceiling. Two forms edit the groups of a drawn map :
'@d     - ufGroupsModification (-> mxSectorsGroups>ModifyGroups) opens up to its fixed number of physical
'@d       slots (mxMaps>MapsMaxGroupsCountForModifctn). Raising it is a designer decision, not code. It
'@d       renames every changed group to a manual GroupID (mxMapIDsHandler>MakeManualGroupGroupID).
'@d     - ufGroupsAssignment (-> mxSectorsGroups>ApplyGroupsAssignment) takes over beyond : one row per
'@d       group, one row per top-level sector, its controls built at run time (mxUfCtrlEventsHGrpsAssignment).
'@d       It caps the top-level sectors, not the groups (mxMaps>MapsMaxSectorsCountForGroupAssignment). It
'@d       edits the groups in place : a group keeps its GroupID, and an added one takes a free code
'@d       (mxMapIDsHandler>MakeFreeGroupID : a manual ID first, then any code of the GroupID width, never
'@d       a reserved one).
'@d   Both end in mxSectorsGroups>FinishGroupsModification.
'@d
'@d EMPTY GROUP  (mxSectorsGroup>HasMembers)
'@d   A group without member sector has no value (CalculateValue writes none), no data shape
'@d   (mxDataShapes>DrawDataShapes) and no legend line ; its label stays in the model. A deactivated row
'@d   of ufGroupsAssignment is such an empty group, and the form reopens it deactivated.
'@d
'@d LABEL DESCRIPTOR  (mxSectorsGroup.LabelStore, enum peI18N_TMODES_STORES) : see 4.03 GROUP LABELS.
'@d
'@d CALCULATION MODE (peFCT_UFFRMT_GRPCALCN_OPTIONS, mxSectorsGroups)
'@d   SUM = 1 / AVERAGE / MEDIAN / MINIMUM / MAXIMUM / COUNT / WEIGHTEDAVERAGE - how a group's value
'@d   aggregates the numeric values of its members at one level, per data token (SetCalcMode /
'@d   SetCalcLevel / SetCalcWeightToken, persisted by SaveCalcSettings). COUNT counts values. A group
'@d   with nothing to aggregate stores the "not defined" text, as a sector without data ; an empty
'@d   group stores nothing.
'@d   CalculateAllValues / CalculateValuesForDShpType write the group values into Map>Data.
'@d   SETTINGS - CalcSettings holds one row per token (mode, level, weight token, in the order of
'@d   ceRNG_BACKUP_COL), sector labels excluded. A type's calculated tokens share one setting : GrpCalc
'@d   writes them together, and the form and the legends read the first one. SyncCalcSettings runs at
'@d   every data update : a token still there keeps its row ; a new token takes the setting of its type's
'@d   first calculated token already there, else the average of level 1 without weight. A weighted
'@d   average turns plain when its weight token is gone or reads a column of its own type, since a data
'@d   weighs nothing by itself.
'@d   WEIGHT - any data column of the map but the type's own. A weight follows its column, never its
'@d   token ID : mxMap>UpdateDTypesAndDShapes reads WeightColumns before the tokens are rebuilt and calls
'@d   RepointWeights after ; ufDataChoice>IsAnyGroupWeightLost asks before a weight column is dropped.
'@d   THE FORM - the "Calculation" tab (ClPage_GrpStgs) of a type's All levels page in ufFormatting2 exists for
'@d   sector colors, bars, circles, pies and autonomous labels, and is hidden on a map without groups
'@d   (>GroupCalcPagesVisibility). Three lists - calculation, level, weight - prepare the setting, and
'@d   Apply runs it (mxUfCtrlEventsHFormatting2>GrpCalc), refusing a weighted average without weight. A
'@d   pie offers sum, average and weighted average only : the other modes compute each part apart, and
'@d   the parts would no longer share one whole (ufFormatting2>InitGroupCalcComboBoxes). A page is set
'@d   back to the model whenever it is entered (>SyncGroupCalcCombos).
'@d   REPAINT - mxSectorsGroups>RecalculateGroupValuesOfType repaints what the groups change, never the
'@d   whole map. Sector colors reclassify and repaint the group level (ApplyDiscretization, ApplyColoring).
'@d   Charts : the groups' charts are rewritten, and every bar and circle chart of the type when its max
'@d   moves, since all the charts of a type share one scale. Chart data labels are set text (AutoText
'@d   off), so the groups' are written again (mxDataChart>RefreshSeriesDataLabelsCaption) ; group
'@d   autonomous labels read their text again (InitText).
'@d   LEGEND - mxLegendShapes>GroupCalcCaption writes the calculation line ("Sum by group (Countries)",
'@d   "Weighted average by group (Countries, by Population)"). It is the second title line of the
'@d   group-level color legend (GroupLegendTitle) and of the group-level autonomous labels legend
'@d   (ComputeCategoricalInputs).
'@d
'@d COLORING : see 1.10
'@d
'@d *** COHERENCE LANDMINES ***
'@d   - peFCT_GLISTS_COLINDXS duplicates the groups-block columns of ceRNG_GLISTS_COL on purpose
'@d     (the public output contract of GetGroupsList) : keep both in sync (see 1.021).
'@d   - Persistence : a group's descriptor (LabelStore) has its own backup column,
'@d     ceRNG_BACKUP_COL_GROUPS_LABELSTORE. Load raises when it is not numeric : a GroupID says nothing
'@d     of its label source. See 2.06 / 4.03.
'@d   - A group color is addressed by GroupID, never by rank : ModifyGroups reshuffles the order.


'@d#1. Logical structures / 1.021 Groups lists
'@d
'@d GROUPS LISTS
'@d   A groups list serves dynamic grouping : sector keys, in one or several code spaces, and their
'@d   groups, stored according to the mode the list declares (below).
'@d
'@d GROUPS LISTS HAVE TWO MODES  (peFCT_GLISTS_MODES ; metadata MODE, tokens "TAGS" / "PARTITION")
'@d   TAGS      : independent labels - a country is in the G20 and the OECD and NATO.
'@d   PARTITION : exactly one group per sector - a municipality is in one river basin.
'@d   Mandatory and fail-loud (GroupsListMode) : there is no sane default, and guessing would silently
'@d   change what a map tells. The tokens are language-invariant, like a code space.
'@d
'@d THREE SHEET TYPES FOR HANDLING GROUPS LISTS  (peOBJ_MTYPES_SHTTYPES)
'@d   GROUPS             Grps<serial>   the groups list sheet : what a map reads at draw time
'@d   GROUPSTRANSLATION  GrpT<serial>   its translation matrix sheet (see 4.03)
'@d   GROUPSMATRIX       GMtx<serial>   the flat authoring table sheet the user fills, deleted once its list exists
'@d   A list is generated from a matrix, and modified through a working copy - never edited in its
'@d   library : a PRODUCT list rewritten on the user's machine would lose the change at the next update.
'@d   Lists live in libraries, like the sources they serve (see 2.09).
'@d   Service : mxMapsGroupsListSheet
'@d
'@d THE GROUPS-LIST SHEET  (a fixed frame ; row 1 holds the headers of every block)
'@d   A->B   metadata : labels in A (decorative, never read), values in B ; rows title / language /
'@d          TRANSCODE (the GrpT codename) / CODESPACES / MODE (ceRNG_GLISTS_ROW).
'@d   D->H   groups   : ParentedID (the matrix header token) | SourceID (the GroupID key) | short label |
'@d                    long label | taxonomy node (optional, see 1.022). The SourceID is what every reader
'@d                    keeps - maps (PadGroupID), translation keys, catalogue - with no fallback on the
'@d                    ParentedID : it is mandatory.
'@d   J...   matrix   : 5 key columns (J->N, their headers declared in CODESPACES), 2 free label columns
'@d                    (O->P, human reading only), then the group columns. The frame does not move with
'@d                    the number of keys actually filled.
'@d   Storage follows the mode :
'@d   > TAGS = cross-tab, one boolean column per group whose header is the group ID;
'@d   >PARTITION = flat, one column under the reserved header csGLISTS_GROUPCOLHEADER holding each sector's GroupID.
'@d   Reserved header matches no token, so the two forms tell themselves apart for free.
'@d   peFCT_GLISTS_COLINDXS is the public column contract of GetGroupsList.
'@d   A map keeps its list by codename only (mxMap>GrpsLstSheetCodeName), resolved user libraries first
'@d   (mxMapsLibraries>SheetByCodeName) : a list replaced in place keeps its maps. A user list holding the
'@d   codename of a product list would shadow it for every map : the serial ranges keep them apart (see 2.01).
'@d
'@d READING GROUPS (all in mxMapSourceSheet, each a function of its arguments)
'@d   GetNewMapGroupsBySourceID  : SourceID -> padded GroupID for a (list, group) - the membership
'@d                                authority, read alike by the drawing, the tree and InitDynamic ;
'@d   GetNewMapGroupSectorCounts : mode-agnostic "is this group non-empty here", one call answering
'@d                                for every group (the catalogue coverage is built on it) ;
'@d   GetNewMapGroupAndMapIntersection : a facade over the authority, for the wizard.
'@d   A service called on both sides of the wizard / drawing seam takes the list and the group as
'@d   arguments, never from its carrier's ambient state (see 3.11).
'@d
'@d CREATING A NEW LIST ('workflow' 5.1, 5.2)
'@d   1. ufAddNewGroupsMatrix collects the source, the level, the mode (first : it decides what the
'@d      controls will demand), the title, the label language and, optionally, the code space of the
'@d      groups (an editable combo : naming a space no source carries yet is the normal order). One
'@d      matrix at a time (PendingGroupsMatrix).
'@d   2. CreateGroupsMatrixSheet writes a GMtx pre-filled like a data sheet : SourceID and sector label of
'@d      every sector of that level (A-B) ; the user types the group code (C), long label (D), short label
'@d      (E) and taxonomy node (F). The headers are composed for the case at hand (GroupIDHeader : in
'@d      capitals, the length to keep ; TaxonomyNodeHeader), and the node is pre-filled when the groups'
'@d      code space says where they sit (mxMapsCodeSpacesSheet>CodeSpaceTerritory). The key is the raw
'@d      SourceID, never a padded ID. PickGroupsTaxonomyNode files the selected groups through a tree.
'@d   3. ControlGroupsMatrix reads the matrix into the shared control engine (control below). An explicit
'@d      control that passes marks the matrix (IsCheckedGroupsSheet) - the only way to enable "Add to my
'@d      library" - and offers to file the nodeless groups under the source's node.
'@d   4. GenerateGroupsListFromMatrix runs the control again, silent, and turns the table into the list :
'@d      groups sorted alphabetically (stable columns, stable colors), each group's first non-empty node,
'@d      Label1 / Label2 = the sector's long / short label, for reading only. The list moves into the user
'@d      library and the matrix is deleted ; the closing message offers the GrpT (CreateTranslationMatrix).
'@d
'@d MODIFYING A GROUPS LIST ('workflow' 5.3)
'@d   StartGroupsListModification copies the list into the active workbook (CopySheetToActiveWorkbook)
'@d   and keeps the full key of the original ; one modification at a time (PendingGroupsListCopy). A
'@d   working copy is a list sheet outside any library (mxMapsSheets>IsAGroupsListWorkingCopy, twin of
'@d   IsAProcessedMapSourceSheet) : it reads the codename, which Excel carries with the copy.
'@d   SaveGroupsListCopy, after a silent control : the original's library writable (a user library, or
'@d   any in the dev build) -> Yes / No / Cancel. Yes = mxMapsSheets>ReplaceSheetContents : the sheet, its
'@d   codename - all a map keeps - and its translation pointer stay. No, or a shipped original = a new list
'@d   in the target library, named by the user (prefilled with the original's name) ; its translation
'@d   matrix follows (DeriveTranslationMatrix) or the inherited pointer is cleared.
'@d
'@d CONTROL (one engine, two readers : the matrix when creating, the working copy when modifying)
'@d   CheckGroupsRows runs the rules on normalized rows : group definitions (row, group, long, short,
'@d   node - ceRNG_GRPDEF_ROW) and memberships (row, sector, group - ceRNG_GRMMBR_ROW). A matrix row is both ; a list
'@d   keeps them apart (groups block, membership matrix). The rules : the metadata (mode, title,
'@d   language) ; per definition a GroupID in capitals, no "_", not the reserved GroupID1, a long label,
'@d   one label and one node per group, a node that exists ; per membership a known sector (when the
'@d   source is known), once in a partition, a unique pair in tags ; as a set, free codes of one length
'@d   and none longer than the map's codes ; the declared code spaces in the dictionary, group codes
'@d   within the lengths of theirs ; codes against their code list (unknown = fault, retired = note) ;
'@d   groups against the sources declaring their space.
'@d   ControlGroupsMatrix adds what only a matrix knows : its source - the sectors of the level, the map's
'@d   code width, the source's node. ControlGroupsList (ReadGroupsListRows) adds the structure of a list,
'@d   read the way a map reads it : CODESPACES pairs well formed, a key column declared and present,
'@d   tokens and GroupIDs unique, every group column and flat value naming a token, one storage form,
'@d   flags TRUE / FALSE ; its sectors are judged against the code list of its first key column. Notes,
'@d   never blocking : a group with no sector - only when the memberships could be read -, and a group
'@d   the original list had that the copy dropped.
'@d   A control reports, it never raises ; its messages are localized templates (GetTextWith, see 4.03).
'@d
'@d CATALOGUE CONVENTIONS
'@d   A list meant to travel keeps GroupIDs of 3 characters at most : the narrowest source it claims to
'@d   serve bounds it. A wider GroupID is left intact by PadGroupID, matches nothing, and is filtered
'@d   out of the offer (see 1.023). What bounds a list is the width of its GroupIDs, not that of its keys.


'@d#1. Logical structures / 1.022 Maps taxonomy
'@d
'@d   Maps are classified in a tree of territories. The root level says which geography applies, not
'@d   what the map is : 1 Earth, with the full UN M49 tree below (continents, sub-regions, countries),
'@d   and 0 Other worlds (another planet, a fictional world - the catch-all, which M49 cannot host).
'@d   There is no class by nature (administrative, statistical zonings, cartograms, institutional
'@d   sets), and no typology of maps : the axes that tell two sources apart already exist under another name (issuer, level,
'@d   territory, projection, lineage, vintage).
'@d
'@d NODES
'@d   mxMapsTaxonomySheet (Maps-level service) owns node identity, hierarchy walking and localized
'@d   node labels. Node IDs are materialized paths ("1|150|155|276") : a node ID carries its own
'@d   ancestry (GetParentNodeID, GetNodeAncestors, GetNodeDepth : 1 = class ... 4 = country).
'@d   Storage : the Maps_Taxonomy sheet and its translation matrix, in the REFERENCE library (the
'@d   TaxonomySheet getter fails loud when missing). The tree displays down to TreeMaxDepth ;
'@d   GetDisplayNodeID truncates a node to that depth.
'@d
'@d WHO CARRIES A NODE
'@d   - a source : SetSettingsMapTaxonomyID, set by the ufAddNewMapSource picker (GetNodeIDs) or by
'@d     the arg sheet's TaxonomyID column (see 2.05). An untagged or unknown source falls under node 0,
'@d     the catch-all (GetSourceNodeID).
'@d   - a group of a groups list : an optional column (GMtx column F, list column H), validated by
'@d     NodeExists when filled (see 1.021). Lists without it keep working : their groups simply do not
'@d     appear under a node. This is what lets "World x Africa" answer under Africa.
'@d   - a sectors type of the reference data : the class-1 node of the territory it describes,
'@d     validated by NodeExists when the dictionary loads (see 1.024).
'@d
'@d WHO READS IT
'@d   ufMapsInfos navigates the catalogue on it : own and cumulative counts per node (GetNodeCounts),
'@d   following the active filters and rewritten in place so that expansion and selection survive a
'@d   tick. A node is served by a source directly, or through one of its groups (mxMapsTaxonomyCoverage,
'@d   see 1.026).


'@d#1. Logical structures / 1.023 Sectors namespaces and code spaces
'@d
'@d CODE SPACES AS THE WAY TO ENSURE DETERMINISTIC PAIRING
'@d   Sectors on a map and groups lists meet on sectors' IDs, which are defined in a set of codes calles a code space.
'@d   A sector's ID (a 'code') means nothing without the code space it belongs to (matched blindly on n letters,
'@d   a German Land "BRA" (Brandenburg) reads as Brazil in a list of countries keyed by ISO3, and "NOR" (Normandy) as Norway).
'@d   The code space is therefore the contract between the two production lines - the sources, where
'@d   a source declares the space of each level, and the groups lists, where a list declares the space
'@d   of each key column, where keys are codes.
'@d   The code space, then the GroupID width, decide which groups lists ufMapChoice offers (see below).
'@d
'@d THE REFERENCE LIBRARY HOLDS THE PRODUCT CODE SPACES
'@d   LIBRARY CONTENT
'@d   A source or a groups list declares a code space by its name alone (EU-NUTS-2024-L2) ; what that name
'@d   means lives in the reference library, read by mxMapsCodeSpacesSheet, a Maps-level service.
'@d   This reference library holds:
'@d     Maps_CodeSpaces           - a list of code spaces, one row per code space : label, issuer, version, code length min / max,
'@d                                 the space its codes nest in by definition (NUTS Ln in Ln-1, French
'@d                                 municipality in department), Wikidata property, reference URL ;
'@d     Maps_SectorsTypes         - one row per sectors type of a territory : its territory, order and
'@d                                 the spaces coding it (see 1.024) ;
'@d     Maps_SectorsTypes_i18n    - the translations of the sectors types (see 1.024) ;
'@d     Codes_<issuer>            - one sheet per issuer : the code lists of its spaces, their labels and
'@d                                 translations (see 1.025)
'@d   The link between territories and sectors types is many-to-many. A territory has sectors types,
'@d   each coded by one or more spaces (e.g. the departments of France  carry several spaces), and one space may code
'@d   several sectors types (NUTS 3 codes the regions of Europe and the departments of France).
'@d   Correspondences between spaces ("01" <-> "FRK21") are not reference data : a groups list holds
'@d   them, one key column per space, which lets one list serve sources coded in different spaces.
'@d   CONTROLS
'@d   The dictionary is shipped data : its consistency is checked when it is first read (raises error 825), an
'@d   inconsistency being a defect of the shipped file, never of the user's work (see 2.10). Asking it
'@d   for an entry it does not hold raises an error 826 ; a missing label does not.
'@d   The declarations of a source or a list are checked at their control : a space the dictionary
'@d   lacks, or a code outside the lengths of its space, is refused (see 'workflow' 3.1).
'@d
'@d NAMING A CODE SPACE
'@d   <AUTHORITY>-<SCHEME>[-<VERSION>][-<LEVEL|VARIANT>], e.g. ISO-3166-1-A3, EU-NUTS-2024-L2 (NUTS :
'@d   the EU's statistical regions), FR-INSEE-COG (the French municipalities, coded by Insee, the
'@d   national statistics institute). The authority is the body publishing the nomenclature ; the
'@d   version is mandatory as soon as the nomenclature is versioned and two editions circulate
'@d   (EU-NUTS-2021-* beside EU-NUTS-2024-*).
'@d   The prefix MX- is reserved for a space the add-in invents, where the authority publishes no code
'@d   of that shape : e.g. MX-NE-ISO-3166-2 holds the subdivision codes of Natural Earth as they
'@d   stand, placeholders included.
'@d   The pairing is an equality of strings, never a compatibility : GroupsListKeyColumnHeader
'@d   compares UCase$(Trim$()) as it stands, so two spaces almost the same never meet.
'@d
'@d WHO DECLARES WHAT
'@d   - a SOURCE declares, per level, the code space of its sector codes : the "Code spaces" setting,
'@d     read by mxMapSourceSheet>GetSettingsCodeSpaceOfLevel (e.g. level 1 = ISO-3166-1-A3).
'@d   - a GROUPS LISTS declares, per key column, the space it indexes : its CODESPACES metadata cell, a
'@d     list of pairs "<column header>=<code space>" (mxMapsGroupsListSheet>GroupsListCodeSpaces ;
'@d     GroupsListKeyColumnHeader answers which column carries a given space). The pair reads like the
'@d     sheet and separates the two natures : an internal column name, the contract of an external authority.
'@d   - optionally, the groups of a list : one more pair, on the reserved group column header. A list
'@d     whose groups are a code space can serve as a level over the source declaring that space -
'@d     what opens composed sources. Captured at matrix creation, controlled by the groups control engine
'@d     (CheckGroupsRows, see 1.021).
'@d   The scripted svg-import refuses a source that declares nothing, before Mapshaper runs (2.05).
'@d
'@d HOW A GROUPS LIST IS PAIRED WITH A SOURCE
'@d   Only at the top level (level 1) : the list's key column is the one declared for the map's level-1
'@d   space ; membership is decided there and inherited downwards (see 1.02).
'@d   Strict filtering : an undeclared side, source or list, matches nothing.
'@d   A groups list is offered only if compatible with a map source - same code space and a GroupID width
'@d   that fits the map (ufMapChoice>FillGroupsListsCombo with GroupsListMaxGroupIDLength ; the catalogue
'@d   applies the same test, mxMapsTaxonomyCoverage>PairIsCompatible). The failure is visible - the list is not
'@d   offered - never a silently empty map.
'@d   The spaces hold native codes : a pairing compares SourceIDs, never padded IDs (see 4.02).

'@d#1. Logical structures / 1.024 Sectors types
'@d
'@d WHAT A SECTORS TYPE IS
'@d   The notion comes from ISO 19112 LocationClass : a kind of official territorial unit of a country,
'@d   holding an official code system. "Communes" (France), "Bundeslaender" (Austria), "Wojewodztwa"
'@d   (Poland) are sectors types ; Paris, Tyrol and Mazovia are places. It serves two purposes - naming
'@d   a map level (the legend title "Regions", "Communes", in the map's language), and organising a tree
'@d   territory > sectors type > code space so that a groups list can be chosen. The link between a map
'@d   level and its type goes through the code space : the level declares the space its units are coded
'@d   in, the map declares its territory, and the rule below deduces the type.
'@d
'@d THE SHEET (Maps_SectorsTypes, beside Maps_CodeSpaces in the reference library, see 1.023)
'@d   A  the key, <ISO3>-<LABEL in ASCII> ;
'@d   B  the territory : a class-1 taxonomy node, empty = the world ;
'@d   C  the label, plural, in the territory's own language ;
'@d   D  the order, 1 = coarsest, no gap inside one territory ;
'@d   E  the spaces coding this type, separated by the project field splitter, most usual first ;
'@d   F  the unit label, the same word singular.
'@d   Translations go to Maps_SectorsTypes_i18n, two rows per type : SectorsTypeLabel (plural)
'@d   and SectorsTypeUnitLabel (singular).
'@d
'@d THE KEY IS COMPUTED, NEVER TYPED
'@d   <ISO3>-<label in ASCII capitals> : POL-WOJEWODZTWA, DEU-LAENDER, FRA-INTERCOMMUNALITES. The
'@d   world and Europe have no ISO3 : prefixes WORLD- and Europe-, labels in English.
'@d   To ASCII : a German label expands its umlauts (ae, oe, ue, ss) ; every other language only loses
'@d   its diacritics (HUN-TELEPULESEK, SWE-LAN) ; the letters Unicode does not decompose go through a
'@d   table ; anything outside A-Z and 0-9 disappears.
'@d
'@d THE LABELS
'@d   In the official language of the territory ; for a country with several, the majority official one
'@d   (Belgium in Dutch, Switzerland in German, Luxembourg in Luxembourgish, Canada in English, Finland
'@d   in Finnish, Cyprus in Greek, Malta in Maltese, Ireland in English).
'@d   Latin alphabet throughout : Greek in ELOT 743 without the tonic accent, Bulgarian in the 2009
'@d   official system, Ukrainian in the 2010 one, Macedonian in the national romanisation, Serbian in
'@d   its co-official Latin alphabet, Japanese in Hepburn with macrons (dist/scripts/geodata/_common/translit.py).
'@d   No parentheses anywhere : no acronym, no qualifier - the loss is accepted.
'@d   Plural in Label, singular in Unit Label ; a language without a plural has both equal.
'@d   The order classes levels that do not always nest (Irish NUTS 2 regions and provinces) : it then
'@d   follows the unit count.
'@d
'@d THE CODE SPACES OF A TYPE (column E : how to fill it)
'@d   Column E lists the spaces whose codes identify the units of the type. An existing space comes
'@d   first (EU-NUTS-2024-L1/L2/L3, ISO-3166-2) ; a new one only when none fits.
'@d   NUTS : a NUTS level goes on a type only when both cut the country into the same units. One local
'@d   difference is accepted (Italy : NUTS 2 splits Trentino into its two autonomous provinces) ; a wide
'@d   one rules the space out (Greece : NUTS 3 groups 35 of the 74 regional units).
'@d   ISO-3166-2 : it goes on every type of the country whose units it codes, several types if need be
'@d   (Belgium : regions and provinces). That is what the standard does, and it is what causes the ties
'@d   (see TIES).
'@d   A national space : only when a national body publishes an official code list for the type and no
'@d   existing space covers it ; named <ISO2>-<ISSUER>-<UNIT>, the issuer being that body (1.023). When
'@d   two official code systems coexist for one type, both are listed (Czechia, Cyprus, Slovakia, Italy).
'@d
'@d NAMING A LEVEL  (mxMapsCodeSpacesSheet>GetSectorsTypeForTerritory)
'@d   A level title comes from the four-step cascade of 4.03 (mxMapSourceSheet>GetLevelTitle). Its step 3
'@d   asks this sheet for a sectors type, from the level's code space and the source's taxonomy node :
'@d   1. candidates : the types whose column E cites the space ;
'@d   2. kept : those whose territory contains the source's - the world (empty territory), the source's
'@d      own node, or one of its ancestors ;
'@d   3. the deepest territory wins : a national type beats a European one, which beats a world one ;
'@d   4. two winners at one depth raise 830 (peERR_ERRHDL_CODENBR_SCTRSTYPEAMBIGUOUS), never one picked
'@d      at random (see TIES) ;
'@d   5. no candidate kept : no type, and the cascade goes on to its step 4 (the native label).
'@d   The title is then the type's unit label, singular, in the map's language. An unknown space raises.
'@d   A level left without a type is usually a data fault : the source filed under the wrong taxonomy node.
'@d   The space is not always enough : the Paris-Lyon-Marseille source codes its arrondissements (the
'@d   districts of these three cities) in FR-INSEE-COG, like the French municipalities, so step 3 names
'@d   them "Communes". A type "Arrondissements" would not help : same territory and same space, hence a
'@d   tie. The cure is step 2 of the cascade, the per-level override "#<level>" in the source's matrix.
'@d
'@d TIES: THE ELEVEN TIES, KEPT ON PURPOSE
'@d   A tie is a space citing two types of one country, so the rule raises on a map of that country
'@d   coded in that space. Eleven remain, all in ISO-3166-2 (Czechia, Spain, Estonia, United Kingdom,
'@d   Hungary, Ireland, Iceland, Italy, Lithuania, Portugal, Serbia), plus Belgium in the base. They
'@d   are kept : removing ISO from one of the two types would name the map wrong, with no error. They
'@d   bite only on a map coded in ISO - the same map in the national space or in NUTS has a single
'@d   candidate. No current source is concerned ; the resolution waits for a source of those countries.
'@d
'@d TWO TAXONOMY EFFECTS TO KNOW
'@d   Cyprus and Turkey sit in Western Asia in the UN M49, so the EUROPE-NUTS* types (territory 1|150)
'@d   do not contain them : a map of Cyprus coded in NUTS 2 stays without a level name, Turkey being
'@d   covered by its own types. Kosovo has no class-1 node and is not covered ; Serbian code lists hold
'@d   Kosovo codes, to be filtered if those lists are built.
'@d
'@d NOMENCLATURES THAT MOVE  (nothing to do yet)
'@d   NUTS 2027 (EU regulation 2026/195) will succeed EU-NUTS-2024-* ; the United Kingdom left NUTS
'@d   2024, so its registry codes are the NUTS 2021 ones, closed at the end of 2023, and they stand for
'@d   ITL 2021 (the UK's own regions), ITL 2025 differing ; the Ukrainian NUTS changes in 2027 ; Bulgaria drops its
'@d   "zones" and "statistical districts" terms in 2027 ; Hungary returns from varmegye to megye.
'@d   ISO-3166-2 lags behind the reorganisations.
'@d   Two families are documented as weak and kept without a decision : a label that is not a proper
'@d   national name (Malta, Albania, Spain, Serbia, the Greek nomoi), and a layer that does not cover
'@d   the whole country (Hungarian cities with county status, Spanish islands, Portuguese autonomous
'@d   regions, English regions).
'@d   Ukraine is not covered : its KATOTTH codes are 19 characters, more than a SourceID holds (4.02) ;
'@d   its research is kept apart ('workflow' 7.5).

'@d#1. Logical structures / 1.025 Code lists
'@d
'@d WHAT A LIST ADDS TO THE DICTIONARY
'@d   The dictionary says what a space is ; a code list says which codes exist in it. A lengths check lets
'@d   a Natural Earth placeholder ("XX-X01~") or a merged municipality through ; only a list tells a code that
'@d   never existed from a real one, and a code that existed from one still in force.
'@d   Status of a code (peFCT_CDLIST_CODESTATUS) :
'@d     CURRENT   in the list, no end date ;
'@d     RETIRED   in the list, with an end date : the source predates a merger or a recoding ;
'@d     UNKNOWN   never in the list.
'@d   A list is optional : a space without one is checked on its lengths only (1.023). Hence the contract
'@d   of mxMapsCodeListsSheet>CodeStatus : it raises on a space without a list (828), so that "no list"
'@d   never reads as "unknown code". HasCodeList comes first ; the label, parent and end-date getters
'@d   stay tolerant ("" when unavailable).
'@d
'@d THE SHEET  (one per issuer, translations included)
'@d   Codename prefix "Code" (peOBJ_MTYPES_SHTTYPE_CODELIST, mxMapsSheets>IsACodeListSheet), kept in the
'@d   REFERENCE library (see 2.09) but read in any library (SheetsOfTypeAcrossLibraries) :
'@d     A:B   metadata : B2 the issuer (mandatory), B3 the source, B4 its licence, B5 its edition date,
'@d           B6 the spaces the sheet holds, separated by the project field splitter ;
'@d     D     the code space of the row, one of those B6 declares ;
'@d     E:I   code and label as the issuer writes them, parent code (in the parent space the dictionary
'@d           declares), valid from, valid to - dates as text "YYYY-MM-DD", empty = not known / still
'@d           current. Retired codes stay, dated ;
'@d     J...  one column per language, headed by its LCID, read by header and in any order.
'@d   One sheet per issuer, not per space : an office publishes its nomenclatures together, at one
'@d   edition, under one licence (Insee the French regions, departments and municipalities ; Eurostat
'@d   the NUTS levels). Provenance stays true : another provenance is another issuer, hence another sheet.
'@d   The translations are columns of the code sheet, not a separate matrix : GetLocalizedCodeLabel reads
'@d   the row GetCodeLabel has already loaded, one column further.
'@d   A territory's name belongs to its code space, not to each source that draws it : it is translated
'@d   once for every source coded in that space. One name per code and per language, no text type : a
'@d   short name is a display choice of one map and stays an optional override in the source's matrix.
'@d   The name of a municipality is not translated : such a list leaves its language columns empty.
'@d
'@d LOADING AND CHECKS  (mxMapsCodeListsSheet)
'@d   The lists hold tens of thousands of codes (the French municipalities alone) : they are never read all
'@d   at once. Two levels :
'@d   - an index, built at the first question : for each code-list sheet, the spaces its B6 declares. It
'@d     answers "does this space have a list ?" without reading any list. It records where each list
'@d     lives by library UID and sheet codename, never by workbook object : a library closed and
'@d     reopened leaves no dead reference ;
'@d   - the lists : a sheet is read whole the first time one of its spaces is asked about, then kept in
'@d     memory (space -> code -> row).
'@d   One space, one sheet : a space is declared by one sheet only, and a sheet holds rows of the spaces
'@d   it declares only.
'@d   The lists are product data : any fault raises 827.
'@d   - the sheet : an issuer, at least one space, every space known to the dictionary and declared by
'@d     no other sheet, the sheet inside a library ;
'@d   - the table : a header row ; each language column headed by a language code, once ;
'@d   - each row : a declared space, a code, the code once in its space and within the space's lengths,
'@d     dates empty or "YYYY-MM-DD" (a cell Excel turned into a real date is accepted and rewritten) ;
'@d   - each declared space : at least one row.
'@d   On a fault the cache is dropped, so nothing half-read is served. After editing a sheet by hand :
'@d   ClearCache.
'@d   Spaces are compared upper case ; codes as written, trimmed, case-sensitive ("xkx" is not "XKX").
'@d
'@d DETECTING THE SPACE OF A LEVEL
'@d   mxMapsCodeListsSheet>DetectCodeSpaces takes the codes of one level and ranks the spaces whose list
'@d   holds some of them, best first (columns peFCT_CDLIST_DETECTION_COLS) :
'@d     COVERAGE   codes found / distinct codes given              - does the list explain the level ?
'@d     SHARE      current codes found / current codes of the list - does the level fill the list ?
'@d   Ranked on coverage, then share. Only the lists whose code lengths, read in the dictionary, fit at
'@d   least one of the codes are opened.
'@d   Share is the tie-breaker that matters : the French region codes are department codes too - both
'@d   lists hold them all, but they fill most of the regions list and a small part of the departments one.
'@d   A real tie remains when two editions share their codes (NUTS 2021 / 2024 in France) : the caller
'@d   offers both, never picks silently. Caller : ufSourceCodeSpaces, the declaration asked at control.
'@d
'@d RESOLVING A NAME THROUGH THE LIST
'@d   mxMapSourceSheet>GetSectorLabel, the twin of >GetLevelTitle : (1) the source's matrix ; (2) the
'@d   code list of the space declared for the sector's level, at the key = its SourceID ; (3) the native
'@d   label. Step (2) holds for the long label only, and is skipped when the asked language is the
'@d   source's own : the native word there is the one the source chose, and no shared exonym replaces
'@d   it. The matrix thus keeps the first word in every language : it carries the source's own wording,
'@d   its short names, and the codes no official list holds.
'@d   Seeding follows : a new matrix (mxMapSourceSheet>Get18nMatrixSheetArray) gets no row for a sector
'@d   whose code its level's list holds - read first, a filled cell would override the official name.
'@d   Still seeded : the codes no list holds, the background rows, the groups and the textual metadata.
'@d   Existing matrices are left as they are.
'@d   The user never writes in a list : the lists ship in the REFERENCE library, and the user writes in
'@d   the matrix of their own source, which lives in their library and survives an update. A key absent
'@d   from a matrix is added by typing its row in the editing copy (EditTranslationMatrix), which
'@d   ImportTranslationMatrixToAddIn writes back whole.
'@d
'@d CONTROLS : UNKNOWN REFUSED, RETIRED REPORTED
'@d   - mxMapSourceSheet>ControlNewMapSourceSheet, check 18 : every code of a level whose space has a
'@d     list, judged once per level (a multi-part sector spans several rows). Unknown fails the control ;
'@d     retired writes an orange line with its end date and does not block. Both counts run to the end,
'@d     only the displayed lines are capped. A level whose space has no list is left to check 17.
'@d   - mxMapsGroupsListSheet>CheckGroupsRows 4b (the matrix control and the list control) : the sector
'@d     keys against the list of the level's space - or of the list's first key column's - and the
'@d     GroupIDs against the list of the groups space (AppendCodeListVerdict). Unknown is a fault ;
'@d     retired a note, the MsgBox writing at most clMAX_MATRIX_NOTES of them.
'@d   Never at load : an existing source keeps drawing whatever its codes, as for the dictionary.
'@d   A code missing from the official list is recoded when the source is prepared, never in the add-in
'@d   ('workflow' 7.7).
'@d
'@d   The lists are authored by hand ('workflow' 7.4). dist/scripts/geodata/_common/codelists.py is the Python
'@d   twin of >BuildIndex / >ReadSheet : keep the two in step.



'@d#1. Logical structures / 1.026 The maps' catalogue : searching the classification
'@d
'@d   The catalogue (ufMapsInfos) is where a user looks for a map. It searches the classification
'@d   described above - taxonomy (see 1.022), code spaces (see 1.023), sectors types (see 1.024)
'@d   - through indexes held in memory : it stores nothing of its own and never reads a source row.
'@d
'@d THE QUESTION
'@d   Not "what makes two sources a family" but "how does a user look for a map". Under that angle no
'@d   family key is needed : a family is the set of sources identical on every attribute but the
'@d   projection, and a filter computes it.
'@d
'@d TWO SERVICES  (named by their function)
'@d   mxMapsSourcesSearch    the search index : a gpcTable with one row per source and one list per
'@d                          searchable attribute (peFCT_MSINDX_ATTRIBTS : label, library, taxonomy,
'@d                          level-1 code space, all code spaces, projection, geocoding, levels,
'@d                          sectors, availability, display node, source provider), filled by one
'@d                          range read per source.
'@d                          The code spaces are indexed twice, on purpose : CODESPACE1 (the level-1
'@d                          space, the pairing key of the groups lists, see 1.023) and CODESPACES
'@d                          (every declared space, any level, stored joined "A|B|C" -
'@d                          mxMapSourceSheet>GetSettingsDeclaredCodeSpaces, Me>JoinedCodeSpaces).
'@d                          The catalogue searches on the second : a map of Europe drawn from NUTS 0
'@d                          to NUTS 3 codes Bulgarian districts at its level 4.
'@d   mxMapsTaxonomyCoverage the sources groups : one row per (source, groups list, group) holding at
'@d                          least one sector, filed under the group's taxonomy node
'@d                          (peFCT_MSINDX_GSRCATTS). A node is served by a source directly, or by one
'@d                          of its groups ("World x Africa").
'@d   The index stores codes, never labels : the projection is a code, and booleans are locale-invariant
'@d   tokens (BooleanAttributeValue - CStr(True) reads "Vrai" on a French machine). Only the map label
'@d   is localized.
'@d
'@d BUILD AND INVALIDATION
'@d   Builds are private and lazy. mxMaps>ProcessNewMap calls EnsureIndexBuilt before any form is
'@d   loaded, under the wait window : a build triggered from inside a modal form could not show a
'@d   modeless window (see 3.05).
'@d   Invalidate drops the index and bumps Generation ; the coverage compares the generation it was
'@d   built on and rebuilds itself. Invalidators : a source import or edit (FinalizeMapSource), the
'@d   Available toggle of ufMapsInfos, MapsLibraries>Refresh, and a change of the interface language.
'@d   The map language dropdown must not invalidate : the index reads on a bare wrapper whose Parent is
'@d   Nothing, so localization falls back on the interface language.
'@d   The coverage makes one call per compatible <source, list> pair (PairIsCompatible : code space and
'@d   width, see 1.023), each call answering for every group (GetNewMapGroupSectorCounts).
'@d
'@d THE FACET RULE
'@d   The values offered on an attribute are those still reachable given the other attributes - that
'@d   attribute being removed from its own computation (ReachableValues). Three theorems, not
'@d   precautions :
'@d   1. an empty list becomes impossible : a combination no source carries is never offered ;
'@d   2. ticking a value never shrinks the selector where it was ticked, so a choice can always widen ;
'@d   3. a selector never has to be rebuilt from its own event - which would destroy the tree row whose
'@d      click is still on the stack.
'@d   It is not a cartesian product : SourceKeysMatchingFilter intersects the rows attribute after
'@d   attribute (NarrowKeys), each pass walking only the survivors of the previous one.
'@d   A selector whose attribute carries fewer than 2 distinct values is not shown ; it appears by
'@d   itself the day the catalogue makes it discriminating.
'@d
'@d A CODE-SPACE TICK IS A PAIR <space, territory>
'@d   Ticking NUTS 3 under Bulgaria asks for NUTS 3 maps of Bulgaria, not for every NUTS 3 map : the
'@d   filter value is mxMapsSourcesSearch>CodeSpaceTick, "<space>@<territory>" - the territory being the
'@d   leaf's sectors type's. A bare space stays a valid value (the groups-list wizard filters on bare
'@d   level-1 spaces). NarrowKeysByCodeSpace keeps a source when one of its spaces, any level, is ticked
'@d   and its taxonomy node lies on the tick's line of descent (mxMapsTaxonomySheet>AreOnSameLineage :
'@d   the territory itself, an ancestor - a map of Europe holds Bulgaria -, or a descendant - ticking
'@d   under Europe brings the maps of France ; compared segment by segment, "1|15" is no ancestor of
'@d   "1|150"). An untagged source answers only an unscoped tick.
'@d   Limit, accepted : the taxonomy node is where a source is filed, not its extent - a map of Germany
'@d   that also draws its neighbours does not answer a tick under Austria.
'@d
'@d THE FORM  (ufMapsInfos)
'@d   One form, seven trees (gpcTreeView), each in its own frame :
'@d   |--> the taxonomy tree      (coTxonmyTrvw, FrameC_TaxoTrv) : where to look - one node selected,
'@d   |                            each node captioned with its count of maps ;
'@d   |--> four selectors         tick trees, one per index attribute, each narrowing the search :
'@d   |                            code spaces (coCdSpTrvw, FrameC_CdSpTrv, with a search field),
'@d   |                            projections (coProjTrvw, grouped by conserved property), libraries
'@d   |                            (coLibrTrvw), source providers (coSrceTrvw) ;
'@d   |--> the maps tree          (coMapsTrvw, FrameC_MapsLst) : the sources and sources groups that
'@d   |                            answer, one to be chosen ;
'@d   `--> the sectors tree       (coTrvw, FrameC_TreeCtl) : the sectors of the chosen map, beside the
'@d                                list of its settings.
'@d   The filter is a dictionary of attribute -> values, written and read through mxMapsSourcesSearch
'@d   (SetAttributeFilter, GetAttributeFilter, CopyFilter) : the form never builds one by hand. Its
'@d   events, the selection kept across a refresh and its localization by hand : see 'workflow' 6.21, and 4.03.
'@d
'@d THE SELECTORS SEE A WIDER FILTER THAN THE LIST  (SelectorScopeFilter)
'@d   What the user sees : once a taxonomy node is selected, the maps tree lists two kinds of rows - the
'@d   sources filed on that node, and the sources groups filed on it. A sources group belongs to a
'@d   source filed elsewhere : for example, a world map whose groups list holds Africa shows under
'@d   Africa as its Africa group.
'@d   The trap : a selector offers only the values of the sources the filter keeps. Filtered on the
'@d   node alone, the selectors ignore the world map - its projection, its library, its code spaces are
'@d   not offered, although its group is in the list.
'@d   The rule : the selectors filter on the node plus the node of every source holding a group on it
'@d   (mxMapsTaxonomyCoverage>DisplayNodesCovering), so the world map's values are offered. The maps
'@d   tree and the counts keep the node alone : under Africa, the world map appears through its group,
'@d   never as itself.
'@d
'@d THE CODE-SPACE TREE
'@d   Arranged by the reference data, territory > sectors type > code space (1.024) : the hierarchy
'@d   cannot be read from the string (ISO-3166-1-A3 would split into ISO/3166/1/A3).
'@d   |--> what it shows : a space sits under a sectors type only where a reachable source carrying it
'@d   |    lies on that type's territory's line of descent (mxMapsSourcesSearch>ReachableCodeSpaceNodes,
'@d   |    ufMapsInfos>IsCodeSpaceReachableAt) - no Bulgaria when no source covers it. A reachable space
'@d   |    the dictionary lacks shows under Unclassified, so that no source becomes unreachable ;
'@d   |--> its shape : the world and the continent of every shown territory always shown
'@d   |    (ciCDSP_SKELETON_DEPTH = 2), sub-regions only when they code something ; places in bold,
'@d   |    sectors types plain and first ; a territory holding both its own types and sub-territories
'@d   |    gathers its types under a "Whole territory" node ;
'@d   |--> its ticks : one space under several types gives twin leaves, synced per tick (space and
'@d   |    territory), never per space ; a tick is never folded away ;
'@d   |--> its folds : folded below its roots at opening, then the user's folds kept across rebuilds
'@d   |    (cdctCdSpExpanded) ;
'@d   `--> its search field : filters the display only. A full pass is built first, which tells what the
'@d        search shows and which ticks it hides (cdctCdSpHiddenTicks) ; ReadCheckedCodeSpaces keeps the
'@d        hidden ticks in the filter, since the filter is read back from the tree.
'@d
'@d THE MAPS TREE
'@d   The sources in bold, each with its sources groups below, captioned by their group alone, sorted by
'@d   label across both producers. A sources group answers for its group's node, not its source's :
'@d   under Africa, the world map's Africa group arrives without the world map, whose node is then a
'@d   plain header (key prefix csMAPS_KEY_HEADER), never selectable.
'@d   Sources groups are offered for ADDMAP only (ListsCouples) - modifying or (de)activating acts on a
'@d   source. The taxonomy counts read the same rule (GetNodeCounts, GetAvailableMapSourcesTaxonomyIDs,
'@d   bWithSourcesGroups) : the taxonomy tree never announces what the maps tree does not show.
'@d   A sources group chosen here pre-arms the wizard (mxMaps.PreArmedGroupsListCodeName /
'@d   PreArmedGroupID, read by ufMapChoice and emptied on read).


'@d#1. Logical structures / 1.03 Sectors, levels, layers and sectors shapes
'@d
'@d SECTOR: MEANING OF CONCEPT
'@d Sector gets its meaning from a set of four different concepts:
'@d   - sector       (mxSector)      : a geographic entity, not a shape.
'@d   - level        (mxSector>Level): the nesting level of a sector (numbered from 0 to 4).
'@d   - layer        (mxLayer)       : a Z-Order paint band. Not a nesting level.
'@d   - sector shape (mxSectorShape) : the Excel shape drawn to represent one sector (of that level and in that layer).
'@d
'@d SECTORS (mxSectors > mxSector)
'@d   mxSector embeds one sector's IDs (SourceID / ParentedID / GroupedID / SourceGroupedID /
'@d   ParentSectorParentedID / GroupID), labels (LongLabel / ShortLabel / LevelLabel), Level, and its
'@d   source geography (LonLatRefPoint, Bbox - WGS84, computed). InstanceUID = ParentedID.
'@d   The ID vocabulary is compositional : see 4.02.
'@d   mxSectors is instantiated three times per map :
'@d     Sectors (the drawn selection) / SourceSectors (the whole source) / SourceBackgroundShapes (the source's background rows).
'@d
'@d SECTOR SHAPES (mxSectorShapes > mxSectorShape)
'@d   mxSectorShape wraps a sector's drawn shape (Implements mxMapShape) and carries both a LayerID (z-order) and a Level (nesting).
'@d   > mxSectorShapes is in charge of the drawing (CreateAllSectorShapes) and the direct
'@d   shape formatting (SetSctShapesFontColor / SetSctShapesFontSize / SetSctShapesLineColor).
'@d   > The coloring model lies in mxMapColoring (see 1.10).
'@d   > mxSectorShapes>CreateAllSectorShapes draws each retained sector into an mxSectorShape and
'@d   registers it. The binding ID is built by mxMapIDsHandler>MakeSectorShapeID
'@d   (GroupID/SectorParentedID + serial + sector-layer segment + level + suffix sctShp_S<serial>).
'@d   > The main (whole) sector uses MakeMainSectorShapeID with the reserved serial "____".
'@d   The shapes are drawn 1:1 in the SVG frame of the source (see 1.07).
'@d
'@d LEVEL (mxSector>Level)
'@d   Sectors may form a nesting hierarchy (e.g. region > department > municipality) ; a sector's Level is
'@d   its depth in that tree. Groups sit on level 0.
'@d   Parent link : a level-N sector carries a ParentSectorParentedID pointing to its level-(N-1) parent.
'@d   > Encoded in the ID: the parentedID is the chain of the padded IDs of the ancestors,
'@d   its own last, and its length gives the level (GetLvlFromParentedID - see 4.02).
'@d   > Absolute: a sector's level is read from its parentedID (see 4.02), never from a position, and
'@d     a map holds only the levels it draws - a fragment keeps the level numbers of its source (see
'@d     1.11). Hence mxMapLabels>Build (through >ResolveInto) writes the level rows on the retained sectors
'@d     plus level 0 when groups exist), never on SourceSectors : a level present in MapLevels without
'@d     drawn shapes would send the data consumers out on a false "no numeric data". mxMap>MapLevels
'@d     is a read-only view of those rows (rebuilt when the map's language changes).
'@d   > What it drives : per-level coloring (see 1.10) and the per-level label (LevelLabel).
'@d   > Pseudo-Levels : the enum peIDS_MAPSHP_LEVELIDS also holds two pseudo-levels : peAllLevels
'@d     and the non-sector shape levels (peBackgroundShapesLevel / peGeocodedShapesLevel / peLegendShapesLevel).
'@d   > Traps :
'@d     - GetMaxLevel returns the numerically smallest level, GetMinLevel the finest one ;
'@d     - As Levels are absolute, never loop "For i = 1 To depth" nor "GetMaxLevel To GetMinLevel" : walk
'@d       the levels present (MapLevels keys, with Exists - reading an absent dictionary key creates it).
'@d
'@d LAYERS (mxLayers > mxLayer)
'@d   A layer is a stacking band of shapes by type, used for z-ordering shapes.
'@d   > Default order (mxMapIDsHandler>GetIDLayerDefaultOrder, constants csIDS_SHPUID_LAYERID_*) :
'@d   frame / legends / oceans / neighbouring lands / sectors shapes / water shapes (lakes, rivers) /
'@d   geocoded shapes / data shapes / credits box.
'@d   > mxLayer holds MapShapesList (ShapeUID -> z-position, gpcSortableList) and moves shapes up/down (ShapeUp / ShapeDown / Update).
'@d   The list is lazy : Invalidate flags it, the first read rebuilds it - and mxMapShapes>Update invalidates every
'@d   layer, a derived cache being invalidated by what it derives from (see 4.08).
'@d
'@d THE SECTORS SPECIFIC LAYER-NUMBER (a sector-specific attribute)
'@d   Beyond z-order and nesting level, sector shapes carry a "sectors-layer number" (iSctrsLayerNbr)
'@d   woven into the LayerID segment : a sector-shape layer segment is "1" + levelID + sectorsLayerNbr (MakeSectorShapeID).
'@d   GetIDSectorsLayerNumber reads it back ; mxSectorShapes>LoadSectorsLayersCount derives Map>SectorsLayersCount from the shapes.
'@d   Coloring settings are keyed by the pair <sectors-layer number, level>.
'@d

'@d#1. Logical structures / 1.031 MapShapes : the drawn-shape families
'@d
'@d WHAT A MAPSHAPE IS
'@d   Every Excel shape the add-in draws on a map sheet is wrapped by an mx object implementing the
'@d   mxMapShape interface, and the code reaches the shape only through that wrapper. It carries the
'@d   identity (InstanceUID / ShapeUID), the Excel shape itself (BuiltInShapeObj), its place in the
'@d   drawing (Level / LayerID / Placement / Visible) and its text (MapShapeText, see 1.042 / 1.043).
'@d   A sector (mxSector) is not a shape : it is the geographic entity a sector shape stands for (see 1.03).
'@d
'@d THE FIVE FAMILIES (Implements mxMapShape)
'@d   Family      Class               On mxMap           Excel shape                       Level
'@d   ----------  ------------------  -----------------  --------------------------------  -----------
'@d   sector      mxSectorShape       SectorShapes       freeform from the source path     from its ID
'@d   data        mxDataShape (*)     DataShapes         chart, or a label box             from its ID
'@d   background  mxBackgroundShape   BackgroundShapes   freeform from a source row, or    pseudo "Z"
'@d                                                      a synthetic frame / ocean
'@d   geocoded    mxGeoCodedShape     GeocodedShapes     oval                              pseudo "Z"
'@d   legend      mxLegendShape       LegendShapes       msoGroup                          pseudo "L"
'@d   (*) mxDataShape is itself an interface, implemented by mxDataShapeBarChart / mxDataShapePieChart /
'@d       mxDataShapeCircleChart (bubble) / mxDataShapeLabel.
'@d
'@d   sector      the drawn geography, the family the coloring policy paints (see 1.10)
'@d   data        a value drawn on a sector or a group : a chart or a label (see 1.04 / 1.05)
'@d   background  the backdrop : frame, ocean, lakes and rivers, neighbour land (see 1.09)
'@d   geocoded    a point placed from its lat/long, not from the sectors' geometry (see 1.06)
'@d   legend      the legend of one representation : title + swatch / label pairs (see 1.08)
'@d   There is no group family : a group has no shape of its own (see 1.02).
'@d   The pseudo-levels come from peIDS_MAPSHP_LEVELIDS (SetIDLevelID) : shapes that belong to no
'@d   sector level.
'@d
'@d ONE CONTRACT, ONE DELEGATE
'@d   mxMapShape serves twice : as the Implements contract, and as the delegate each concrete shape
'@d   holds (ciMapShape) and forwards to, so the common state is written once. The concrete classes
'@d   also expose public twins of the interface members : a call typed As mxMapShape never reaches a
'@d   twin, so a call index shows twins without callers - alive by polymorphism.
'@d   The data shapes add a second tier : each data-shape class forwards the mxDataShape members to an
'@d   mxDataShape delegate (ciDataShape).
'@d   mxMapShape>Visible keeps its own value : its Get does not read the Excel shape back (see 1.08).
'@d
'@d IDENTITY (ID anatomy : 4.02)
'@d   InstanceUID = ShapeUID, for every family : it is the key of mxMapShapes>Item. Sector, data,
'@d   background and geocoded shapes read it from the name of their Excel shape ; a rename or a deletion
'@d   made by hand is cancelled by the shapes watch (mxMapShapes handlers, see 3.02).
'@d   The ID carries what the code must know without a lookup - group prefix, parentedID, layer and a
'@d   suffix naming the family and its token (_sctShp_S01, _bgdShp_B01, _gcdShp_O01 ; see 1.04) :
'@d   Level and LayerID are parsed back from it (mxMapIDsHandler>GetLvlFromID / GetIDLayerID), data and
'@d   geocoded shapes taking their layer from their object type (GetIDDefaultLayerIDFromObjectType).
'@d
'@d THE AGGREGATE : mxMapShapes  (mxMap>MapShapes)
'@d   One collection of every family, for what all shapes share :
'@d   |--> Populate rebuilds it from the family collections - sector shapes always ; data, background
'@d   |     and legend shapes when there are some ; geocoded shapes only when drawn
'@d   |     (AreGeocodedShapesDrawn) - with a level / type-token index (ByLevelAndTypeTokenID) ;
'@d   |     Update drops and rebuilds it and invalidates every layer ;
'@d   |--> the formatting attributes table persisted to the backup (MapShapesAttributesTable, 2.07) ;
'@d   |--> the formatting snapshot and its selective undo by reload category
'@d   |     (SaveFormattingSnapshot / RestoreFormattingSnapshot, see 2.07) ;
'@d   `--> the shapes watch (MapShapesEventsWatch, see 3.02) and its size / position caches
'@d        (RefreshGeometryCaches).
'@d   The family collections keep what is specific to a family : what to draw, and how it behaves.
'@d
'@d WHO DOES WHAT TO A SHAPE
'@d   CREATE   each family collection decides what is drawn : SectorShapes>CreateAllSectorShapes,
'@d            DataShapes>CreateAllDataShapes, BackgroundShapes>DrawFromMapSource / DrawBackFrame /
'@d            DrawNeighbourShapes, GeocodedShapes>DrawAllGCShapes, LegendShapes>UpdateAllLegendTypes.
'@d            mxMapShapesDrawer makes the Excel shape : DrawMapShape (autoshape / textbox / chart,
'@d            peOBJ_DRAWER_SHPTYPES, see 1.05) and DrawFreeForm (a freeform from the path coordinates of
'@d            the source sheet, read by mxMapsSvgPaths - see 2.03).
'@d   FORMAT   colors : mxMapColoring (see 1.10) ; text : mxMapShapeText (see 1.042 / 1.043) ; chart
'@d            components : mxDataShapesFormatter (see 1.044) ; one value on one shape : the interface
'@d            setters (SetFillColor / SetLineColor / SetFontColor / SetFontSize).
'@d   PLACE    geometry, z-order, group / ungroup / delete / select : mxMapFormatter, every mutation
'@d            bracketed by the shapes-watch suspension (see 3.02) ; the z-order bands are the layers
'@d            (mxLayers, 1.03).
'@d   PERSIST  the attributes table (see 2.07) ; legends and geocoded objects also keep their own backup
'@d            table (see 1.08 / 1.06).


'@d#1. Logical structures / 1.04 Datatypes and tokens
'@d
'@d  THE DATA-SHAPE TYPE MODEL - mxDataShapeTypes > mxDataShapeType > mxDataShapeTypeToken
'@d    TYPE  (mxDataShapeType)      = one renderable data category (bar type, pie type, label type...).
'@d          Holds DType, BuiltInShapeType (Excel chart type / textbox / autoshape), Label, IsDrawable,
'@d          TokenMin/MaxValue and a Tokens collection.
'@d    TOKEN (mxDataShapeTypeToken) = one data column bound into a type. Carries its parent TypeID,
'@d          TokenID / SerialID / SerialNumber, DataColumnIndexInSource (the source column it reads),
'@d          IsUsedForCalculations and MapObjectType (peIDS_MAPOBJ_OBJTYPES).
'@d    A concrete mxDataShape (bar / pie / bubble / label) is drawn for a type's token ; its ShapeUID
'@d    ends in that token's suffix, so the ID handler recovers which type/token a shape belongs to.
'@d
'@d  THE SUFFIX  (mxMapIDsHandler, 11 chars) - how a type/token becomes an ID tail
'@d    suffix = _[MapShapeType(3)][ExlType(3)]_[MapObjectType(1)][Serial(2)]   (built by SetSuffix)
'@d    MapShapeType (peIDS_MAPOBJ_SHPTYPES) :
'@d        bgd background / sct sector / clr color / ccl circle or bubble /
'@d        bar bar / pie pie / aut label / gcd geocoded / lgd legend / grp group
'@d        (6-char : series / gneric / toplvl).
'@d    ExlType (peIDS_MAPOBJ_EXLTYPES)      : Shp / Clr / Cht / Lbl / "".
'@d    MapObjectType (peIDS_MAPOBJ_OBJTYPES): T type-page / B background / S sector / C container-chart /
'@d        D data / O geocoded / L legend / G group / A all / "" none.
'@d
'@d  TYPE <-> TOKEN <-> SUFFIX ARTICULATION
'@d    Each shape token pairs with a matching object-type :
'@d          - sct<->S             (Sector shape)
'@d          - sct+Clr<->C         (Color model)
'@d          - bar/pie/ccl+Cht<->D (Data charts)
'@d          - aut+Lbl<->D         (Data labels)
'@d          - bgd<->B             (Background shape)
'@d          - gcd<->O             (geocoded Objects shape)
'@d          - lgd<->L             (Legend shape)
'@d          - grp<->G             (Group shape)
'@d    The last 4 chars = SetDataShapeTypeTokenID = object-type char + serial ; the 2-digit serial
'@d    disambiguates successive token instances of one type (_D01, _D02, ...).
'@d
'@d  RESERVED SERIALS / SUFFIXES  (carved out so real instance serials start at "01")
'@d    "____"  main (whole) sector serial (csIDS_SHPUID_SCTSERIALID_MAIN) ; other sectors get 0001..9999.
'@d    "_D00"  sector-label serial (object D + serial 00).
'@d    "_C00"  sectors-colors-frame serial (container C + serial 00).
'@d    "_D01"  First data serial - immutable (= sctClr_D01), the default data token.
'@d    "_AAA"  the "all" token (object-type A repeated) - controls acting on every object.
'@d    "_TMP"  template token serial.
'@d    Defaults : sector _sctShp_S01 / background _bgdShp_B01 / geocoded _gcdShp_O01.
'@d
'@d  THE INSTANCE IS THE IDENTITY OF A SERIES
'@d    A type has an instance ID, _barCht_T02 : its type part (_barCht, mxDataShapeType>DType) is shared by
'@d    every series of one chart family - two bar series are _barCht_T02 and _barCht_T03. So a series is
'@d    found by its instance, never by its type part :
'@d    |--> a shape   : DataShapeTypeTokenTypeIDs(shape.DataShapeTypeTokenID) = the instance ID ;
'@d    |--> a chart   : its container token (..._barCht_C01), which its name ends with ;
'@d    |--> a label   : its data token (..._autLbl_D05) : a type of standalone labels has no container ;
'@d    `--> data and attributes : token by token (mxData lists, MapShapes attributes rows).
'@d    A type-part match is wrong for whatever is held per series : the form's token pages, the data lists
'@d    renamed, the charts rebuilt and the attributes purged by a chart-type change, the charts hidden by
'@d    a visibility box, the legend swatch read on another series. The type part stays right for what
'@d    holds for the whole family : a label (GetLabelFromSuffix), routing a handler, composing a control
'@d    name, the generic and sector order lists.
'@d
'@d  FRAMES, TYPES AND THE OPTIONAL COLORS  (ufDataChoice, mxDataShapeTypes>InitDTypesAndDTypeTokens)
'@d    When choosing data to draw on a map in ufDataChoice,
'@d      > Frame Cnn draws type T(nn+1) ;
'@d      > T00 is the sector labels, which hold one data token (_sctLbl_D00) and no container
'@d      > Frame C00 is the sector colors, and it is optional.
'@d    An unticked frame, colors included, yields no type, only a placeholder that keeps the serials of the next frames.
'@d    The sector labels are optional too, but their type always exists : the map's choice
'@d    (AreSectorLabelsDrawn, project block of the backup) only stops their shapes from being drawn
'@d    (IsDrawable), so the slot D00 stays reserved and resolves. It is reversible at every ufDataChoice
'@d    opening : IsDrawable stops the creation, it never deletes, so unticking deletes the drawn labels
'@d    (mxDataShapes>DeleteSectorLabelDataShapes) - otherwise they would stay with their legend gone.
'@d
'@d  NOTES
'@d    - The builder is SetSuffix (there is no MakeSuffix).
'@d    - peRadar (rdr) / peLine (lne) are declared in peIDS_MAPOBJ_SHPTYPES but have no case in
'@d      SetMapShapeType yet -> reserved / unimplemented.
'@d    - Full ID anatomy (group prefix / long ID / layer / level / suffix) : see 4.02.

'@d#1. Logical structures / 1.041 Use of .IsNew types and tokens attribute
'@d
'@d  The .IsNew flag (on a DataShapeType and on each of its tokens) marks freshly-created
'@d  types/tokens so DrawDataShapes knows what to draw. Set on definition, read on drawing.
'@d
'@d  > First definition
'@d    |--> SET  : ufDataChoice>UserForm_QueryClose > mxMap.InitDShpTypesDataDShapes
'@d    |          > DataShapeTypes.InitDTypesAndDTypeTokens : AddDataShapeType (type .IsNew = True ; tokens .IsNew = True)
'@d    `--> READ : mxMap.InitDShpTypesDataDShapes > mxDataShapes.DrawDataShapes
'@d
'@d  > Reload
'@d    `--> SET  : mxDataShapeTypes.Load : AddDataShapeType (type .IsNew = True ; tokens .IsNew = True)
'@d
'@d  > DTypes / DShapes modification
'@d    |--> SET  : mxMap.BackupDTypes (DataShapeTypesBackup.InitDTypesAndDTypeTokens)
'@d    |          ufDataChoice>UserForm_QueryClose > mxMap.UpdateDTypesAndDShapes
'@d    |          > DataShapeTypes.InitDTypesAndDTypeTokens (type .IsNew = True ; tokens .IsNew = True)
'@d    |--> SET  : mxDataShapes.ModifyDataShapes (reconciled against DataShapeTypesBackup)
'@d    |          |--> type not in backup : type .IsNew = True, and all its tokens .IsNew = True
'@d    |          `--> type in both       : type .IsNew = False ; per token :
'@d    |                                    token not in backup -> .IsNew = True, else .IsNew = False
'@d    `--> READ : mxDataShapes.ModifyDataShapes > mxDataShapes.DrawDataShapes
'@d
'@d  > Chart-type change
'@d    `--> SET  : mxDataShapes.ModifyDataShapesChartType
'@d               only when the change implies a new type : AddDataShapeType (type .IsNew = True ;
'@d               new tokens added with .IsNew = True)  -- not read here (rebuilds directly)
'@d
'@d  > Groups
'@d    `--> READ : ufGroupsModification / ufGroupsAssignment>UserForm_QueryClose > mxSectorsGroups.ModifyGroups
'@d               / ApplyGroupsAssignment > FinishGroupsModification > CreateGroupsDataShapes
'@d               > mxDataShapes.DrawDataShapes

'@d#1. Logical structures / 1.042 MapShapeText according to MapShape Type
'@d
'@d   Shape              (mx class)                    MapShapeText content          Source (InitText)
'@d   ------------------------------------------       -------------------------     -------------------------------------
'@d   Geocoded object    (mxGeoCodedShape)             object label                  set on load into GCOShapes
'@d   Background         (mxBackgroundShape)           long label                    SourceBackgroundShapes(<id>)>GetLabel
'@d   Sector             (mxSectorShape)               sector label                  SectorShapes>SetText (per LabelSetting)
'@d   Data shape         (mxDataShape...)
'@d     Chart*           (...circle/bar/pieChart)      chart title                   Sectors(<id>)>GetLabel  (group: SectorsGroups(<id>).GetLabel)
'@d     standalone label (...Label)                    data value                    Data(<tokenID>, <id>)
'@d     sector label**   (...Label)***                 sector/group label            Sectors(<id>) / SectorsGroups(<id>).GetLabel
'@d   Legend             (mxLegendShape)               legend title                  not via InitText : BuildLegendOnSheet / TitleOverride
'@d
'@d   *N.B.   -- a chart's per-point value labels (the numbers on each bar / bubble / pie slice) are not MapShapeText.
'@d              They are the chart's own data labels, wrapped by mxDataSeriesLabel and driven by mxDataChart
'@d              (SetSeriesDataLabelsVisible / RefreshSeriesDataLabelsCaption).
'@d              Their caption is the point value from Map>Data, formatted (DigitsCount, NumberFormatInPercent).
'@d              Do not confuse with a standalone label shape (mxDataShapeLabel standalone), a MapShape whose MapShapeText also shows a value.
'@d
'@d   **N.B.  -- "sector label" exists in two forms, both reading Sectors(<id>)>GetLabel :
'@d              - on the sector polygon itself : mxSectorShape (LabelSetting long/short/value + IsLabelVisibleInShape) ;
'@d              - as a standalone data-shape label (code sctLbl) : mxDataShapeLabel (LabelType = sector).
'@d
'@d   ***N.B. -- a sector shape's text is composed : its label and its value in one shape, two
'@d             paragraphs, one font per part - SCTLABELSETTING (long / short label), SCTVALUEFONTSIZE and
'@d             SCTVALUEFONTCOLOR for the value, FONTSIZE / FONTCOLOR staying the label's (see 2.07).
'@d             mxSectorShape>SetText re-renders it whole ; the value part comes from
'@d             mxMapShapeText>FormatValuePart, which records the raw value and gives one decimal the first
'@d             time (DigitsCount still unset) - the text is never read back to guess its decimals.
'@d             Centring : WordWrap off and overflow, the shape centred on the sector.

'@d#1. Logical structures / 1.043 MapShape objects text procedures
'@d
'@d  ==== 1. Text definition (where the displayed text comes from) ====
'@d
'@d  > Initial creation
'@d    |==> MapShape text (incl. chart-container title)
'@d    |    |--> DrawMap >...> AddxShape > InitTextBuiltInParent            (wires TextBuiltInParent)
'@d    |    `--> DrawMap >...> AddxShape > InitTextAndFormatting > InitText (sets Me>Text per shape type, cf. table above)
'@d    `==> Chart series data labels
'@d         |--> DrawDataShapes >...> mxDataChart>AddSeriesToNewChart
'@d         `--> mxDataChart>SetSeriesDataLabelsVisible                     (creates the point labels)
'@d
'@d  > Reload (map reopened)
'@d    |==> MapShape text
'@d    |    |--> mxMaps>LoadMap >...> AddxShape > InitTextBuiltInParent
'@d    |    `--> InitTextAndFormatting > ReloadTextAndFormatting            (restores text + format from backup)
'@d    `==> Chart series data labels
'@d         |--> mxMaps>LoadMap > mxDataShapes>Load > mxDataChart>DataSeriesCollection>LoadDataSeriesCollection
'@d         `--> >DataSeriesLabels>LoadDSeriesLabels  ->  AddDSLabel / ReloadDLabelTextAndFormatting
'@d
'@d  > Modification
'@d    |==> Data shapes or chart type changed
'@d    |    `--> mxDataShapes>ModifyDataShapes / >ModifyDataShapesChartType
'@d    |         `--> mxDataChart>SetSeriesDataLabelsVisible                (re-creates the labels)
'@d    |==> Hide / re-show
'@d    |    |--> MapShape (sectors, background, geocoded) : text visibility
'@d    |    |    `--> mxMapFormatter>DisplayMapShapesText > mxMapShape>DisplayText > MapShapeText>DisplayText (Me>Text / "")
'@d    |    |--> Chart-container title : title visibility
'@d    |    |    `--> mxMapFormatter>DisplayMapShapesText > (chart shape) DisplayText > mxDataChart>SetChartTitleVisible
'@d    |    `--> Chart data labels
'@d    |         |--> sector-label (sctLbl) : MapShapeText path (as above)
'@d    |         `--> other chart labels : mxDataShapesFormatter>SetDChartLabelsVisible > mxDataChart>SetSeriesDataLabelsVisible
'@d    |==> Long / short label
'@d    |    |--> sector shape (sctShp)            : mxSectorShape>SetText          (>Text, >DisplayText, Position)
'@d    |    `--> sector-label data shape (sctLbl) : mxDataShapeLabel>SetSectorLabelText (>Text, >DisplayText, Position)
'@d    |==> Value label hide / show  (bar / ccl / pie)
'@d    |    `--> mxDataShapesFormatter>SetDChartLabelsValueVisible > mxDataChart>SetSeriesDataLabelsValueVisible
'@d    |==> Percent label hide / show
'@d    |    `--> mxDataShapesFormatter>SetDChartLabelsTextInPrct > mxDataChart>SetSeriesDataLabelsTextInPercent
'@d    `==> Group calculation mode  (GrpCalc, ufFormatting2)
'@d         `--> mxUfCtrlEventsHFormatting2>GrpCalc  (the type's calculated tokens) :
'@d              |--> SectorsGroups>SetCalcMode + SetCalcLevel + SetCalcWeightToken ; SaveCalcSettings
'@d              `--> SectorsGroups>RecalculateGroupValuesOfType  (group values into Map>Data, type min/max,
'@d                   then what the groups change repainted - see 1.02)
'@d              N.B. group chart data labels are set text : RecalculateGroupValuesOfType writes them again
'@d                   (mxDataChart>RefreshSeriesDataLabelsCaption) ; group autonomous labels read Map>Data
'@d                   again, on the shape (mxDataShapeLabel>RefreshText). GrpCalc changes values, not formatting.
'@d
'@d  ==== 2. Set and apply format (incl. text wrapping) ====
'@d
'@d  > Initial creation
'@d    |==> MapShape text (incl. chart-container title)
'@d    |    `--> InitTextAndFormatting :
'@d    |         |--> >IsTextNumeric
'@d    |         |--> >DigitsCount, >IsNumberFormatInPercent  ->  InitNumberFormatFromText > SetNumberFormat
'@d    |         |--> >FontSize
'@d    |         `--> >FontColor
'@d    `==> Chart series data labels
'@d         `--> DrawDataShapes >...> AddSeriesToNewChart > SetSeriesDataLabelsVisible
'@d              `--> DataSeriesLabels(sSeriesID)>DefaultLabelFormatting :
'@d                   autotext, line hidden, text wrapping, font size, text format,
'@d                   DigitsCount + number format, caption content
'@d
'@d  > Reload (map reopened)
'@d    |==> MapShape text (incl. chart-container title) : ReloadTextAndFormatting
'@d    `==> Chart series data labels
'@d         `--> LoadMap > mxDataShapes>Load > DataSeriesCollection>LoadDataSeriesCollection
'@d              `--> >DataSeriesLabels>LoadDSeriesLabels  ->  AddDSLabel / ReloadDLabelTextAndFormatting
'@d
'@d  > Modification
'@d    |==> Hide / re-show
'@d    |    |--> MapShape (sector labels incl., outside chart containers/labels) : TxtVisb
'@d    |    |    `--> mxMapFormatter>DisplayMapShapesText >> mxMapShapeText>SetNumberFormat / SetFontSize / SetFontColor
'@d    |    |--> Chart-container title : TtlVisb
'@d    |    |    `--> mxMapFormatter>DisplayMapShapesText > mxDataChart>SetChartTitleVisible
'@d    |    |         >> mxMapShapeText>SetNumberFormat / >SetFontSize / >SetFontColor
'@d    |    `--> Chart data labels (all) : LblVisb
'@d    |         `--> mxDataChart>SetSeriesDataLabelsVisible
'@d    |              >> DataSeriesLabels>DefaultLabelFormatting
'@d    |               / >ReloadDLabelTextAndFormatting + >ApplyPreviousLabelFormatting
'@d    |==> Value label (bar / ccl / pie) : LblVlue
'@d    |    `--> mxDataShapesFormatter>SetDChartLabelsNumberFormat
'@d    |==> Percent label : LblPcnt
'@d    |    `--> mxDataShapesFormatter>SetDChartLabelsTextInPrct
'@d    |==> Group calculation mode : GrpCalc  ->  changes values, not format (see part 1)
'@d    |==> Digits count : DgtsCnt
'@d    |    |--> MapShape (incl. autonomous label autLbl) : mxMapShapeText>SetNumberFormat
'@d    |    `--> Chart labels (all ; value bar/ccl/pie) :
'@d    |         mxDataShapesFormatter>SetDChartLabelsNumberFormat > mxDataChart>SetSeriesDataLabelsNumberFormat
'@d    |==> Percent : LblPcnt
'@d    |    |--> MapShape : mxMapShapeText>SetNumberFormat
'@d    |    `--> Chart labels : mxDataShapesFormatter>SetDChartLabelsTextInPrct > mxDataChart>SetSeriesDataLabelsTextInPercent
'@d    `==> Autonomous label width : ALbWdth
'@d         `--> mxDataShapeLabel>FormatTextWrapping

'@d#1. Logical structures / 1.044 DataShape objects default formatting
'@d
'@d  Dimension formatting
'@d  ChartShape (Height/Width/Top/Left)
'@d     Initial size
'@d       mxDataShapes>DrawDataShapes -> inline or via mxDataChart.AddChartShape)
'@d       mxDataChart>AddChartShape
'@d     Rescaling (Height/Width)
'@d       Chart resized by user       -> mxDataChart.cpChart_Resize >> mxDataShapesFormatter.SetDShapesSize >> mxDataShape.SetDataShapeSize (each implementer)
'@d       each mxDataShape*Chart      -> SetDataShapeSize >> mxDataShape.SetDataShapeSize
'@d
'@d  PlotArea (Height/Width/Top/Left)
'@d     Initial size
'@d                                   -> mxDataShapes.DrawDataShapes / .ModifyDataShapes / .ModifyDataShapesChartType >>
'@d                                          >> mxDataChart.SetChartDefaultFormatting
'@d     Rescaling
'@d         PlotArea resized by user  -> mxDataChart.cpChart_Resize >> mxDataChart.RescaleChartsPlotArea
'@d                                      (a circle chart : laid out again, then put back on its anchor)
'@d
'@d
'@d  General formatting               -> mxDataChart.SetChartDefaultFormatting)
'@d         axis                         SetYAxisMinScale / SetYAxisMaxScale / SetXandYAxisVisible
'@d         bar width / gap              SetSeriesGapWidth / SetSeriesOverlap, from the form's defaults
'@d                                      (DataShapesFormatter>DEFAULTBARWIDTH 20, DEFAULTBARGAP 30)
'@d         bubble scale                 SetSeriesBubbleScale
'@d         chart legend                 SetChartShapeLegendVisible False
'@d         chart-shape fill             SetChartShapeFillVisible False
'@d         chart-shape line             SetChartShapeLineVisible False
'@d         chart title                  SetChartTitleVisible False
'@d         gridlines                    SetXandYGridLinesVisible False
'@d         plot area fill               Chart.PlotArea.Format.Fill.Visible = msoFalse
'@d         plot area line               Chart.PlotArea.Format.Line.Visible = msoFalse
'@d         plot area box                bars : cdblBAR_PLOT* (top 8 / left 10 / 120 x 67), mxDataChart>LayoutBarChart
'@d                                      circles : mxDataChart>LayoutBubbleChart (from ApplyCommonScale)
'@d                                      pies : cdblPIE_PLOT* (36 x 36, centred in 140 x 85)
'@d         style                        on a type change only : mxMapsChartTypes>GetDefaultChartStyle
'@d
'@d  Specific formatting             ->  ufFormatting2 chart-series controls -> mxDataShapesFormatter -> mxDataChart
'@d         bar gap / width              SetDChartSeriesGapWidth >> mxDataChart.SetSeriesGapWidth
'@d         gap depth (3D)               SetDChartSeriesGapDepth : native only - set in Excel, copied to the type
'@d         bar height                   SetDChartBarsHeightScale (coefficient, %) >> mxDataChart.LayoutBarChart
'@d         overlap                      SetDChartSeriesOverlap
'@d         bubble scale                 SetDChartSeriesBubbleScale >> mxDataChart.SetSeriesBubbleScale
'@d         autonomous label width       mxDataShapeLabel.FormatTextWrapping
'@d
'@d  DEFAULTS BY FAMILY
'@d     frame                        140 x 85 (DataShapesFormatter>DEFAULTFRAMEWIDTH / DEFAULTFRAMEHEIGHT) ; a
'@d                                  circle chart 92 high (GetDefaultFrameHeight), its width from its bubbles
'@d     circles                      BubbleScale 255 (the largest bubble 35,5 pt), black outline 0,5 pt on
'@d                                  every new bubble (mxDataChart>SetNewBubbleOutline), re-applied at each show
'@d     bars                         width control 20 -> GapWidth 480, gap control 30 -> Overlap -30
'@d                                  (BarGapWidthFromControl, BarOverlapFromControl : the control's units are
'@d                                  converted for the spin only, never for a value Excel sent)
'@d     autonomous labels            line 0,5 pt, fill 50 % transparent (mxDataShapeLabel>SetLabelDefaultFormatting :
'@d                                  cdblDEFAULT_LINE_WEIGHT, csglDEFAULT_FILL_TRANSPARENCY) ; centred on its anchor :
'@d                                  formatted first, Left / Top taken from the final size (mxDataShapes>DrawDataShapes)
'@d     pies                         diameter 36 pt, slice outline 0,5 pt, written after the VaryByCategories
'@d                                  toggle (which puts each slice back to the style : outline 1,5 pt)
'@d     The frame is reset to these defaults at a chart type change only : a chart that gains a series keeps
'@d     the size it was given. SetChartDefaultFormatting runs again each time a chart gains a series, so a
'@d     default that must not override the user (a bubble outline) cannot live there.


'@d#1. Logical structures / 1.05 Chart model (data shapes)
'@d
'@d  OVERVIEW
'@d    A DataShapeType (enum peOBJ_MTYPES_DSHPTYPS) is the kind of data drawing placed on a sector :
'@d    a label, or a chart family. Each drawn DataShape is an mxDataShape implementer
'@d    (Bar / Pie / Circle-bubble / Label) holding an mxDataChart (see 1.01 >
'@d    data shapes ; the configured type/token model : see 1.04).
'@d
'@d  DATA SHAPE TYPES  (peOBJ_MTYPES_DSHPTYPS, mxMaps)
'@d    TYPENOTSUPPORTED
'@d    LABEL
'@d    CCLCHART            (circle / bubble chart)
'@d    BARCHART
'@d    PIECHART
'@d    commented, TOIMPROVE(feat.) : LNECHART (line), RDRCHART (radar)
'@d
'@d  DRAWING
'@d    All shapes (charts, labels, legend items...) are emitted through the generic drawer
'@d    peOBJ_DRAWER_SHPTYPES (mxMapShapesDrawer) : AUTOSHAPE=1 / TEXTBOX / CHART.
'@d
'@d  *** coherence landmine - adding a DataShapeType ***
'@d    A new DataShapeType means editing all of :
'@d    |--> mxMapsChartTypes>Class_Initialize          (category, 3D, legend, label key, default ChartStyle)
'@d    |--> mxDataChart>AddSeriesToNewChart
'@d    |--> mxDataChart>AddSeriesToModifiedChart
'@d    |--> mxDataChart>ModifySeriesFormula
'@d    |--> mxDataChart>SetChartDefaultFormatting
'@d    |--> mxDataSeriesLabel>DefaultLabelFormatting
'@d    |--> mxDataShapes>CreateNewDataShape
'@d    |--> mxDataShapeTypes>GetMapShapeTypeFromXlShapeType
'@d    |--> mxUfCtrlEventsHFormatting2>InitDShapeLabelPositionOptBtns  (the label positions it accepts)
'@d    |--> mxDataShapes>CarryDataLabelRow                 (how its labels show a value, see below)
'@d    `--> enum peOBJ_MTYPES_DSHPTYPS
'@d    and potentially :
'@d    |--> a new mxDataShape implementer class
'@d    `--> the legend side (enum peOBJ_MTYPES_LGDTYPES + mxLegendShapes) - see 1.08
'@d    Related : mxDataChart keeps the stored SeriesCollectionIndex in sync so later index-based
'@d    series access stays valid .
'@d
'@d  LAYOUT : EACH FAMILY IS LAID OUT BY THE CALCULATION
'@d    Circles   mxDataChart>LayoutBubbleChart (called by ApplyCommonScale, and after every change of bubble
'@d              scale, size, series, type or data - each time followed by the placing on the anchor) :
'@d              |--> Excel sizes a bubble on the frame, never on the plot area : the type's max is drawn
'@d              |     d0 = (smaller side - 10) x 3s / (10 + 3s) wide, s = BubbleScale / 100 ; the frame keeps
'@d              |     its height and takes the width of its n bubbles plus 10 pt each side ;
'@d              |--> the axes are hidden first : shown, they take room and the plot area is not given the
'@d              |     size asked ; X from 0,5 to n + 0,5 (bubble i always at the same place) ;
'@d              |--> the plot area is asked in whole points by excess (Excel truncates InsideWidth and
'@d              |     InsideHeight to the point below), sized from the corner (sized in place, Excel
'@d              |     shrinks it), and what Excel kept is read back to centre it ;
'@d              `--> the Y axis is set on the height kept, H : with Y = root(v) and k = d0 / (2 root(max))
'@d                    points per unit, Ymin = -m / k and Ymax = Ymin + H / k put every bubble's bottom m above
'@d                    the plot's bottom (m = half an outline) ; the size key does not read the axis
'@d                    (mxLegendShapes>BubbleScaleOf reads Point.Width / Y).
'@d    Bars      mxDataChart>LayoutBarChart(height scale) : the frame first, then the plot area from its
'@d              default top ; the coefficient of the form sets the bars' height, in 2D and 3D alike
'@d              (mxDataShapesFormatter>SetDChartBarsHeightScale, the base kept on the anchor). Growing the
'@d              frame does not grow the plot area in proportion (x1,5 : 24,7 -> 67,2 pt) : heights are set.
'@d    Pies      fixed plot area, the size written before the position : a Top written before the height is
'@d              kept only if it fits the current height - otherwise Excel leaves it, without error.
'@d
'@d  ANCHOR  (mxDataChart>GetAnchorOffset, measured on what is drawn)
'@d    circles : the centre of the bubbles' box ; bars : the foot of the bars, in their middle ; pies : the
'@d    plot area's centre. The box is GetPointsBox (Point.Left / Top / Width / Height, #N/A skipped), read
'@d    from the chart area's corner : Point and PlotArea.Inside* are relative to the chart area, 6 x 6 pt
'@d    smaller than the shape and inset by 5/8 of the gap (GetChartAreaInset - reason unknown).
'@d    A shape positioned on a circle chart takes the bubbles' box as its reference, not the frame
'@d    (mxDataShape>SetPosition).
'@d    A 3D column : Point.Height = a + b x value (a, the top face, about 3,5 pt) ; the plot area holds the
'@d    perspective, and its height over the axis range overstates b by about 30 % : the size key reads two
'@d    drawn bars (mxLegendShapes>Column3DUnit).
'@d
'@d  TITLE
'@d    PlaceChartTitle centres the title on what it names (bubbles, bars, disc), just above it and above the
'@d    data labels that precede it ; called after any layout and after a label change (visibility, font size,
'@d    position). A new title has an automatic fill and line : they read Visible and draw nothing, and
'@d    Visible has no hold on them ; SetChartTitleVisible writes a white fill and a black line, hidden, which
'@d    makes them real. Its colors and transparency : SetChartTitleFill / SetChartTitleLine (shown first :
'@d    Excel ignores what is written on a hidden fill or line).
'@d
'@d  DATA LABEL POSITIONS  (the only values DataLabel.Position accepts per chart type ; any other raises)
'@d    2D column       OutsideEnd, InsideEnd, InsideBase, Center
'@d    3D column       NONE
'@d    pie, 3D pie     OutsideEnd, InsideEnd, Center, BestFit
'@d    doughnut        NONE - not even Center, its default
'@d    circles         Above, Below, Right, Left (the form's four ; not measured)
'@d    The form's four option buttons take their captions and their enabled state per type
'@d    (InitDShapeLabelPositionOptBtns, see 3.08).
'@d
'@d  STYLE AND COLORS
'@d    A chart keeps its ChartStyle through a type change. AddChart2's defaults : bubbles 269 (2D and 3D),
'@d    clustered column 201, 3D column 286, pie and doughnut 251, 3D pie 262 (mxMapsChartTypes,
'@d    clDEFAULTSTYLE_* ; Excel has no enum for them). Style 269 fills at 25 % transparency, and a circle
'@d    chart turned pie keeps it unless its style is reset. A fill drawn by the style reads "mixed"
'@d    (Format.Fill.Type -2, a negative transparency) : the truth is in the rendering (Chart.Export, then a pixel).
'@d    A color written explicitly wins over the style - mxDataSeriesPoints>PopulateCollection writes each
'@d    point's color back at every load.
'@d    Colors and transparency are chosen in Excel's own dialog (mxMapsDisplayUtils>PickColorAndTransparency,
'@d    see 'workflow' 6.61).
'@d
'@d  CHANGING THE TYPE  (mxDataShapes>ModifyDataShapesChartType)
'@d    Within one family (2D <-> 3D, pie <-> doughnut) the series are kept, so points and labels keep their
'@d    formatting ; the type's BuiltInShapeType is updated with its tokens (read in session : the label
'@d    positions a doughnut or a 3D column refuses).
'@d    Across families the chart keeps its shape but its series are made again. The new chart takes over
'@d    what the old one had , the data token being the pivot - a series for circles and bars, a slice for a pie :
'@d    |--> read before anything is renamed or deleted : CaptureCarriedChart - positioning and the anchor
'@d    |     point on the sheet, the title (font from the model, fill and line from the chart), each data's
'@d    |     fill (a style fill, read "mixed", is not taken over), whether its label shows, its label UID ;
'@d    |--> the new type's style (GetDefaultChartStyle), series, default formatting, default labels ;
'@d    |--> ApplyCarriedChart : positioning (a reference on a chart of the old type follows its new token),
'@d    |     title made again, fills written after the pie toggle, each label's row copied
'@d    |     (CarryDataLabelRow) then shown again through the stored path, or hidden ;
'@d    |--> after the loop : laid out, then put back - on its reference when it has a position, else its
'@d    |     anchor point where the old chart had it ; the shapes positioned on a converted chart follow ;
'@d    `--> the form's saved controls of those attributes follow their token
'@d          (mxMapBackupSheet>RenameUfFrmtngControlsOfTokens, CarriedControlFunctions) ; the others are
'@d          dropped and the new type gets the form's defaults.
'@d    A label row carries the value differently per family : ShowBubbleSize on a circle, ShowValue
'@d    elsewhere ; the SHOWPERCENTAGE column means "share of the pie" on a pie and "value in percent"
'@d    elsewhere. Translated between bars and circles ; across the pie, the value content keeps the new
'@d    family's defaults and the number format loses its percent. Not taken over : outlines (each family
'@d    has its own, and a point's outline is stored nowhere as a choice), label positions, the coefficient,
'@d    the bars' settings, legends.
'@d    The change is refused before Excel's dialog while a chart of the type is hidden
'@d    (HasHiddenChartsOfType) : a hidden chart's labels read the attributes table, where new labels have no
'@d    row ; asserted again before anything is modified.


'@d#1. Logical structures / 1.06 Geocoded objects
'@d
'@d OVERVIEW
'@d   Geocoded objects are shapes placed from lat/long coordinates (not from the map's sector
'@d   geometry). Object model : mxGeoCodedShapes (collection) > mxGeoCodedShape, held by mxMap.
'@d   mxGeoCodedShape `Implements mxMapShape` (same interface as the other drawn shapes) and adds
'@d   its own geometry (Width) and lat/long coordinates.
'@d
'@d UNIFORM-OVAL MODEL
'@d   Geocoded objects carry no per-object symbol : they are drawn as identical ovals (no SymbolID).
'@d   Geometry is a single shape-level property (Width) ; differentiation is by position (the
'@d   lat/long), not by symbol. A geocoded object is thus fully described by its coordinates + label.
'@d
'@d IDENTITY / IDs  (mxMapIDsHandler)
'@d   Shape type token   : peGeocodedObject          = 'gcd'   (peIDS_MAPOBJ_SHPTYPES)
'@d   Object-type suffix : peGeocodedObjectObjType   = 'O'     (peIDS_MAPOBJ_OBJTYPES)
'@d   Level              : peGeocodedShapesLevel               (peIDS_MAPSHP_LEVELIDS)
'@d   Legend type        : peOBJ_MTYPES_LGDTYPE_GEOCODED       (peOBJ_MTYPES_LGDTYPES)
'@d
'@d SOURCE & PERSISTENCE
'@d   Coordinates source : the sheet named by mxGeoCodedShapes.ObjectsCoordinatesSheetCodeName,
'@d                        validated by IsValidGeocodedSource / IsValidGeocodedSourceArray
'@d   Drawn-state flag   : mxGeoCodedShapes>AreGeocodedShapesDrawn
'@d   Drawing            : DrawAllGCShapes ; the drawer must save the attribute rows it creates
'@d                        (SaveMapShapesAttributesTable), or the reload fails on a shape that
'@d                        resolves but has no attribute row.
'@d   Backup             : the collection is persisted to its backup block ;
'@d                        LoadGCShapes rebuilds it from the backup.
'@d
'@d PROJECTION AND CALIBRATION
'@d   Placing a point is mxMapsProjections>ProjectPoint plus the two-affinity calibration of 1.07.
'@d   Geocoding stays available on a partial drawing (see 1.11).
'@d   ProjectPoint reports a point of the hidden hemisphere through its optional bVisible, and each
'@d   caller decides : the bounds grid ignores the point (else the projected box widens to the whole
'@d   disc), and the calibration skips the sector. The objects placement also refuses a point projected
'@d   outside the drawn map (mxMap>GetDrawnBounds : the back frame, else the union of the drawn shapes),
'@d   counts both kinds of missing points together and says so once, after the loop - a silent
'@d   disappearance would send the user looking for a city that was never drawn.


'@d#1. Logical structures / 1.07 Projections and geocoding calibration
'@d
'@d THE SERVICE
'@d   mxMapsProjections (Maps-level service) is the single source of truth for projections :
'@d     > the catalogue offered to the user (GetLabel, i18n keys PJT_PROJTYPS_OBJ_LBEL_*),
'@d     > the property each one conserves (GetConservedProperty / GetPropertyLabel, enum
'@d       peOBJ_MAPSRC_PJNPROPS : conformal / equalarea / other - the catalogue groups projections by it)
'@d     > all the projection math : enum peOBJ_MAPSRC_PJNTYPES, Type ctProjParams, ProjectPoint,
'@d       GetPresetParams, the Robinson / Lambert / authalic helpers, GetProjectionCodeFromProj4 and
'@d       GetBackFrameGeometry (see 1.09).
'@d
'@d EIGHT PROJECTIONS (validated end-to-end on real backgrounds)
'@d   equirectangular, Web Mercator, Robinson, Lambert conformal conic (ellipsoidal / spherical),
'@d   Albers, LAEA, orthographic, Mollweide. Earth radius is per projection : LAEA (and Mollweide
'@d   when authalic) use the authalic radius 6 371 000 m, the others the GRS80 semi-major axis
'@d   6 378 137 m. Getting this wrong shows as a constant offset or an out-of-scale drift.
'@d   To add a projection : add a Case in GetLabel and in GetConservedProperty.
'@d
'@d ProjectPoint : THREE CONTRACTS
'@d   - limb : the orthographic tests cos c ; a point of the hidden hemisphere is not projected into
'@d     its mirror ghost but reported through the optional bVisible - a datum, not an error, that
'@d     only the caller knows how to use (see 1.06).
'@d   - longitude : the difference to lon_0 is brought back into (-180, 180] once, at the top
'@d     (NormalizedLonDelta - Int, not Fix, which rounds towards minus infinity) ; a recentred world
'@d     map keeps its far side inside its frame.
'@d   - equirectangular ignores lon_0 : right for a +proj=longlat source centred on 0, wrong the day
'@d     a non-zero central meridian appears. The fact is stated in the code.
'@d
'@d PARAMS AT DRAW TIME, NOT AT IMPORT
'@d   When using MapShaper, the mapshaper-run captures two '-info' blocks : before -proj (lat/long bounds) and after
'@d   (projected proj4 params). ParseMapshaperProjParams reads the proj4 string,
'@d   GetProjectionCodeFromProj4 deduces the projection from +proj=, and the params are resolved when
'@d   drawing (fallback : GetPresetParams). On a map source, 'ProjInfo' stores a compact form : the projected proj4
'@d   (ExtractProjectedProj4) plus the annotation lines below, not the whole -info.
'@d
'@d CALIBRATION = two affinities chained, never approximated geometry
'@d   The map is drawn 1:1 in the SVG frame : BuildFreeform / AddNodes receive raw SVG coordinates, so
'@d   a fragment sits at its place in the global frame and the box of the freshly drawn sector shapes
'@d   is the SVG box of the subset.
'@d   (1) projected <-> SVG, given by two annotations of the source : mx-drawn-extent (the projected
'@d       extent of what the import really rendered, ComputeDrawnProjectedBounds) and mx-drawn-svgbox
'@d       (its SVG antecedent, in the frame of the SVG the shapes are built from). Valid for any subset.
'@d       A combined export (decor, ocean) fits its frame to every layer and the land fills only part
'@d       of it : the box is then measured on the land layer of that SVG, never on the land-only SVG.
'@d   (2) SVG -> sheet, given by mx-fragment-svgbox (mxMap>MeasureDrawnSvgBox, annotated by DrawMap in
'@d       the map's ProjectionInfo before any background widens the picture) compared with the sheet
'@d       box read live - which catches any later move or resize, a grouped map included.
'@d   One generic reader, mxMapsSvgImport>ParseAnnotatedBox, reads the annotations.
'@d   Measured on really drawn paths, the calibration is immune to projection bias, source fineness
'@d   and simplification. Never calibrate on a geographic rectangle or on per-sector BBOXes : they
'@d   carry a bias proportional to the latitude extent of the boxes.
'@d   mx-fragment-svgbox is written by DrawMap only : after editing a backup or migrating a source,
'@d   redraw - a reload falls back to scale 1 and places the objects at raw SVG coordinates.
'@d
'@d LEGACY MAPS
'@d   +proj=eqc is a false friend : ParseMapshaperProjectedBounds classes it as projected and divides
'@d   degrees by the earth radius. The marker of an equirectangular legacy source is +proj=longlat.
'@d   Retro-calibration : the origin metadata (official frame, standard parallel, declared centre)
'@d   prevail over typed values ; legacy projection codes do not follow the modern enum.
'@d
'@d KNOWN LIMITS (accepted, documented)
'@d   Robinson is interpolated linearly between the 5-degree nodes where mapshaper uses a cubic
'@d   polynomial : the residual stays under 0.4 px, accepted.
'@d   A geocoded point off the coastline is not a calibration error : import simplification planes
'@d   capes. Discriminant : a nearby inland witness ; lever : an empty Simplify column at import.
'@d   Wikimedia "X on the globe" maps have a non-projective rim : geocoding is exact in their core
'@d   only - a limit of the background, not of the chain.
'@d   See 1.06 ("Geocoded objects") for the shape model, see 1.09 for the limb and the frame geometry.


'@d#1. Logical structures / 1.08 Legend model
'@d
'@d OVERVIEW
'@d   A legend item (mxLegendShape, Implements mxMapShape) is one Excel msoGroup - a title textbox
'@d   plus N swatch<->label pairs - bound to one representation of the map. mxLegendShapes holds the
'@d   items and builds, persists, positions and shrinks them. A legend is piloted where the settings of
'@d   its source live, and its identity is that of its object.
'@d
'@d LEGEND TYPES  (peOBJ_MTYPES_LGDTYPES, mxMaps ; 1-based)
'@d   CLASSBOUNDS = 1   color classes of a level, whatever the discretization method (see 1.10)
'@d   GRADUATED         bars, bubbles      (value-scale mini-chart)
'@d   COMPOSITION       pie, doughnut      (parts mini-chart)
'@d   SERIESKEY         line, radar        (series color / style key)
'@d   DISTRIBUTION      box & whisker      (bespoke swatch)
'@d   CATEGORICAL       autonomous labels
'@d   GEOCODED
'@d   mxLegendShapes>LegendTypeOfDataShapeType resolves a DataShapeType into its legend type.
'@d   A legend whose source type or series token is gone leaves with the shapes (mxLegendShapes>
'@d   DeleteOrphanItems, called by mxDataShapes>ModifyDataShapes) : every Layout redraws all the shown
'@d   legends, and DrawLegend reads the source type first.
'@d
'@d CATEGORICAL  (autonomous labels)
'@d   One item per <type instance, level> : label styling is per level. Inside it, one swatch per token,
'@d   named by its DataLabel, with the fill's transparency (mxLegendShapes>ComputeCategoricalInputs and its
'@d   asglTransparencies ; >FindRepresentativeDShape by token, which prefers a visible shape) ; the level
'@d   in brackets in the title when the type is drawn on several levels (>GetDrawnLevels). Two series on
'@d   one level are two items. A sector label keeps a swatch named after the level ; any other type raises.
'@d   At the group level, the title takes a second line, the calculation (>GroupCalcCaption, see 1.02).
'@d
'@d WIDTH
'@d   mxLegendShape>Width keeps the drawn width ; >SetFrameWidth widens the frame on the sheet only, so
'@d   >Layout measures the blocks on what is drawn and a legend can shrink again.
'@d
'@d IDENTITY : THE SOURCE KEY
'@d   mxLegendShape>SourceKey = "<SourceDshpTypeUID>|<SourceLevel>[|<token>]". A form control reaches
'@d   its items through mxLegendShapes>FindBySource (type UID, token, level) ; the key comes by
'@d   construction from the control name, never rebuilt from a page the model does not know. An
'@d   active control that resolves nothing raises (peERR_ERRHDL_CODENBR_LEGENDNOTFOUND) instead of
'@d   leaving silently.
'@d   Form side (ufFormatting2) : the legend controls sit on the Actions tab of each level page ; a
'@d   data shape has one page for the whole chart and one page per data - pie and autonomous labels
'@d   carry their legend on the chart page, the other types one legend per data. The group level (0)
'@d   has its legend too : one swatch per group, out-of-group included.
'@d
'@d MODES
'@d   Unified graduated legend : one legend for a whole chart (IsUnifiedLegend / SetGraduatedScope).
'@d   The mode is the item itself - a graduated item without a token - so nothing new is persisted,
'@d   and it survives a reload and a new data choice.
'@d   CUSTOM TITLE : TitleOverride, typed on any legend page and applied on enter (the CTxBox_KeyDown
'@d   sink of mxUfCtrlEventsDispatcher) - a Change per keystroke would redraw at every character.
'@d
'@d LIFECYCLE  (mxLegendShapes)
'@d   > UpdateAllLegendTypes (every type) / UpdateOneLegendType (one type) : the map changed
'@d   |--> UpdateItemsForLegendType, per type
'@d   |    |--> ComputeItemsForLegendType : the items the map calls for
'@d   |    `--> ReconcileLegendItems : expected and present = redrawn (RedrawLegend) ; expected and
'@d   |          missing = added (AddLegendShape) ; present and no longer expected = deleted. Delete
'@d   |          leaves gaps : CompactOrders brings OrderInZone back to 1..N
'@d   |--> Layout
'@d   |--> SaveTableLegends (see 2.06)
'@d   `--> mmodCustomRibbon>InvalidateLegendControls
'@d
'@d   > RefreshItem (one item) / RefreshItemsOfType (every item of a DataShapeType) : something the items
'@d     read changed, the set of items did not. RefreshItemsOfType has one caller, the form handler
'@d     (mxUfCtrlEventsHFormatting2>RefreshLegendsOfControl)
'@d   |--> RedrawLegend : the item drawn again in place, its visibility kept
'@d   |--> Layout
'@d   `--> SaveTableLegends
'@d
'@d   > LoadTableLegends (mxMaps>LoadMap) : the items rebuilt from the backup. Visible is read from the
'@d     shape, once per legend : mxMapShape>Visible does not delegate its Get to the Excel shape, and a
'@d     COM read on the path of every shape for the need of one family is not worth it.
'@d
'@d WHAT A LEGEND SHOWS
'@d   Labels say the method : categories = the value ; standard deviation = the sigma rule, then the
'@d   bounds ; fixed intervals = the central bound flagged "pivot" (FormatClassBoundLabel /
'@d   FormatBoundLabel / SigmaLabel). Bounds follow the data format (DigitsCount,
'@d   IsNumberFormatInPercent) ; until the user sets a digits count, it is computed from the bounds
'@d   (AutomaticDigits). Swatches follow the sample : fill, visibility, line and label
'@d   typography are read on a sector shape or a series of the map (SampleSectorShape,
'@d   FindRepresentativeDShape), one COM read per legend.
'@d   The sample of a series is found by its type instance (FindRepresentativeDShape, see 1.04) : never by the
'@d   type part, which two bar series share.
'@d   What Excel draws automatically reads back undefined and is never copied : a pie slice's border weight
'@d   reads -2147483648 whatever the pie, a tri-state may read msoTriStateMixed - writing either back raises.
'@d   The swatch then keeps Excel's default, which is what the map shows.
'@d
'@d CHART LEGENDS : THE KEYS ARE DRAWN
'@d   A graduated legend draws its size key at the exact scale of the map (peOBJ_LGDSHP_SIZEKEYS) :
'@d   |--> bubbles : nested circles, diameter = Point.Width / Y of a drawn bubble (exact to 0,01 pt,
'@d   |     BubbleScaleOf), elbowed leader lines (DrawBubbleSizeKey) ;
'@d   |--> bars : height = plot InsideHeight / axis range in 2D, two drawn bars measured in 3D
'@d   |     (Column3DUnit), DrawBarSizeKey ;
'@d   |--> the samples : 1-2-5 values under the max (NiceSamples) - NiceFloor keeps the first digit of the
'@d   |     max (800 / 400 / 80, no 1,5 step), each with the decimals it needs ;
'@d   `--> a unified legend = a neutral size key + a color key (AppendColorKey) ; pies as round swatches.
'@d   Labels have no inner margin and are centred on their swatches (DrawKeyText). Layout redraws the
'@d   legend at its shrunk size (FontCoef, EffectiveFontSize) instead of shrinking its texts.
'@d
'@d GROUP LEGEND, ORDER, VISIBILITY
'@d   A group-level legend writes values, groups or both on its lines (GroupText, peOBJ_LGDSHP_GRPTEXTS,
'@d   ListGroupsByClass ; combo CmbBox_LgdText on the group level's Legends page, hidden for a qualitative
'@d   palette, which does not read it ; one more column in the legends block, see 2.06). Its title holds the
'@d   data, then the calculation (GroupLegendTitle, which reads GroupCalcCaption ; see 1.02).
'@d   Order : hidden legends are ignored in the rank, a legend shown again goes last (SetItemVisible,
'@d   MoveAmongVisible, VisibleRank, VisibleCount) ; the order spin starts at 1 (designer) and its ceiling is
'@d   the count of shown legends.
'@d   Hiding an object hides its legend (LegendsOfVisibilityBox) ; a type's legend is shared by every level
'@d   and is hidden only once no chart of the type is shown (mxDataShapes>HasVisibleChartsOfType). Fill or
'@d   outline switched on a data page redraws the legends of that type (RefreshLegendsOfControl).
'@d
'@d LEGEND GEOMETRY
'@d   Orientation   (peOBJ_LGDSHP_ORIENTNS) : vertical = 1 / horizontal, propagated by Layout.
'@d   Zone position (peOBJ_LGDSHP_ZNPOSTNS) : left = 1 / right / top / bottom, one per map.
'@d   A side zone too narrow for its block is widened, map-side edge kept ; only the top zone folds,
'@d   since no negative row exists above the map. A space constraint does not divert a user choice
'@d   it can absorb. SetPrintArea is computed on the shapes, never on the theoretical zone.
'@d   Emitted through the generic drawer peOBJ_DRAWER_SHPTYPES (see 1.05 > drawing).
'@d
'@d *** SHAPE-WATCH GUARD ***
'@d   RedrawLegend destroys and rebuilds a legend shape : every entry point that redraws suspends
'@d   mxMapShapesEventsWatch, whose Deleted handler would otherwise undo the deletion and loop
'@d   (invariant R1, see 3.02). And the watcher's own register must follow : every exit of
'@d   mxLegendShapes>Layout resyncs it (mxMapShapesEventsWatch>ResyncLegendShapes, ForgetLegendEntries) - a
'@d   legend deleted under suspension and still registered makes the next chart resize fail.


'@d#1. Logical structures / 1.09 Background shapes : types, rows, modes and frame
'@d
'@d THREE ENUMS, THREE ROLES
'@d   peOBJ_MTYPES_BGSTYPES = the type of one shape : frame = 1 / ocean / lake / river / land / credits,
'@d     stored per source row in the BACKGROUNDTYPE column, credits aside (see CREDITS BOX).
'@d   peOBJ_MTYPES_BGSMODES = the composition mode : NONE = 1 / ocean / FRAME / OCEANFRAME /
'@d     SRCOCEAN / SRCOCEANFRAME. The source's BackgroundDefaultType setting carries one of the
'@d     first four ; the map's draw-time choice (mxMap.BackgroundChoice) may carry all six.
'@d   peOBJ_MTYPES_BGSGEOMS = the synthetic frame geometry (rectangle / ellipse), decided by
'@d     mxMapsProjections>GetBackFrameGeometry from the projection code and its proj4 : a LAEA is
'@d     circular when polar and rectangular when regional (lat_0 is read) ; ellipse for Robinson /
'@d     Mollweide / orthographic.
'@d
'@d BACKGROUND ROWS OF A SOURCE
'@d   Besides its sectors, a source may hold background rows, their nature in the BACKGROUNDTYPE column
'@d   (ocean, lake, river, land). One object may span several rows (continuation rows "&", see 2.03) :
'@d   BACKGROUNDTYPE is filled on every row of the block, and DrawFromMapSource draws once per
'@d   ParentedID - it filters on that column, so without that guard it would draw one object per row.
'@d   Background rows are filtered by their nature (BACKGROUNDTYPE), never by a code prefix.
'@d   They come from the same SVG as the sectors, hence aligned with them by construction ; how the
'@d   import produces them : 2.04 (BACKGROUND LAYERS AT IMPORT).
'@d   The ocean is sent to the back, on the oceans layer : bottom-up, frame / ocean / neighbours /
'@d   sectors, the lakes and rivers above the sectors (layers : 1.03). A synthetic ocean (oval or
'@d   rectangle) is only the fallback of a source without an ocean row.
'@d   Text is locked off on background shapes (mxMapShapeText>DisplayText, single channel).
'@d
'@d THE DRAW-TIME CHOICE NAMES A PROVENANCE
'@d   Four independent choices, made in ufMapChoice and carried by the map (project block, see 2.06) :
'@d     WATER         : from the source (DrawFromMapSource) / synthetic (DrawBackFrame) / none ;
'@d     INLAND WATERS : the source's lakes and rivers, mxMap.AreInlandWatersDrawn - cumulative with
'@d                     any water choice, "none" included ;
'@d     LANDS         : the source's land lines - neighbouring decor, enclaves, countries outside the
'@d                     perimeter - mxMap.AreSourceLandsDrawn, cumulative the same way ;
'@d     FRAME         : an independent checkbox (the *frame modes).
'@d   The form offers only what the source really holds (mxMapSourceSheet>HasSourceBackgroundType).
'@d   DrawFromMapSource filters by family : bBackdrop (ocean / frame), bInlandWaters (lakes / rivers)
'@d   and bLand - one family per question : a source may carry land rows and no ocean row (the NUTS 2024
'@d   sources), and its decor must be drawable all the same.
'@d   The choice applies whatever the perimeter : drawing the source ocean under a fragment is
'@d   legitimate.
'@d   Every caller of DrawMap poses the choice first ; 'none' is a fault (raises error 848).
'@d   The source settings BackgroundDefaultNeeded and BackgroundDefaultType only preselect the form's options.
'@d   Order in mxMap>DrawMap : the neighbours first (DrawNeighbourShapes, see 1.11), then the backdrop.
'@d
'@d THE LIMB IS A PROPERTY OF THE PROJECTION
'@d   The limb - the outline beyond which a projection shows nothing - belongs to the projection, not to
'@d   the drawn data : calibrated on the drawn shapes, the limb of a polar LAEA would follow Antarctica,
'@d   and shrink onto the land without it. The import measures it once (annotation mx-limb-extent, see
'@d   2.04). DrawBackFrame prefers it : its overflow is a pure fraction of the sheet box - no metre, no
'@d   trigonometry.
'@d   No limb, and the frame falls back on the sectors (FRAME = SYNTHETIC) : a source without the
'@d   annotation (a mapshaper run without the limb layer, a regional projection whose limb the import
'@d   dropped), a partial drawing (the limb describes the whole map), or a degenerate drawn extent.
'@d
'@d FRAME = SYNTHETIC
'@d   Without a limb, DrawBackFrame draws an outline on the union bbox of sectors + source ocean (margin
'@d   cdblFRAMEMARGIN). The automatic ocean takes no margin : on a map whose countries are cut by its
'@d   frame (orthographic Europe), the cut sectors' own outline lines the water's edge.
'@d   Excel clamps shapes at (0,0), keeping their size : a frame or a limb born negative first shifts the
'@d   whole drawing, by names through a ShapeRange, each shape entering that range once. The margin
'@d   counted is the one actually drawn, the ocean's included.
'@d   BackgroundShapes>BackFrameShape is the frame, or else the ocean ; Nothing when the map has neither
'@d   (mode NONE, inland waters or land only) : guard every dereference (see mxMap>GetDrawnBounds).
'@d
'@d NAMES  (mxMapIDsHandler>MakeBgdShapeID)
'@d   The frame, the ocean and the credits box drawn by the add-in are single shapes : they share one
'@d   serial (ciSYNTHETICSERIAL), and the type in the name tells them apart. The other background shapes
'@d   carry the parented ID of their source row, a number included, and a serial within it. A name of
'@d   another form is not recognised at load (IsShapeAMapObject).
'@d
'@d CREDITS BOX  (mxBackgroundShapes>DrawCreditsBox, peOBJ_MTYPES_BGSTYPE_CREDITS)
'@d   Drawn after ScaleMap, inside the bottom right of the drawn bounds (mxMap>GetDrawnBounds), and
'@d   idempotent : the previous box is dropped first, so an altered box does not survive the next render.
'@d   One line, right-aligned : the regime (product mention, personal use) then the data attribution, each on
'@d   its own line when the map is too narrow for both.
'@d   The font starts at 8 pt and shrinks only when the longer line exceeds the drawn width, never
'@d   below 6 pt ; past that floor the box overflows rather than cut an attribution. The text may overflow
'@d   the box in height too : clipped, a line that does not quite fit is not drawn at all.
'@d   Its hiding is refused while the product mention is mandatory (mxMapsLicence>ProductMentionIsMandatory,
'@d   see 4.12) in two places, twins documented on both sides : the watcher's VisibilityChanged handler
'@d   (the selection pane) and mmodCustomRibbon>SetMapItemVisible (the ribbon's hide button, which
'@d   suspends the watcher). Its deletion is refused under the same rule (cpMpShpsEventsWatch_Deleted).


'@d#1. Logical structures / 1.10 Discretization and coloring
'@d
'@d CENTRAL NOTIONS
'@d   Coloring a level of sectors answers three questions, each set per <sectors layer, level> :
'@d   - whose value is classified : the color regime - the sector's own data (DATA), or its group's
'@d     aggregated value, classified once on the group level "0" (GROUP).
'@d   - which class a value falls in : the discretization axis (quantiles, intervals, categories...) ;
'@d   - which color a class takes : the palette axis (sequential, diverging, qualitative) ;
'@d   The two axes do not know each other (see TWO INDEPENDENT AXES). The regime sits above them : it
'@d   chooses which level's axes paint the sectors. A level in GROUP regime keeps its own axes, still
'@d   computed but not displayed (see COMPUTE IS NOT DISPLAY, COLOR REGIME).
'@d
'@d COLOR REGIME  (_ColorRegime, peFCT_UFFRMT_COLORREGIMES : DATA = 0 / GROUP = 1)
'@d   Says where a level's sectors take their color : the class of their own value (DATA), or the
'@d   color of their group (GROUP). Set per <sectors layer, level>, not per map : one map may paint
'@d   its regions by group and its departments by data. Seeded DATA ; GetColorRegime reads DATA when
'@d   the key is absent.
'@d   One painter for both : ColorSectorsAsSectors reads the regime and gives each sector either its
'@d   class color or GetGroupColor(GroupID). The level's own classification is recomputed either way
'@d   (see COMPUTE IS NOT DISPLAY) : going back to DATA finds it intact.
'@d   A change of group colors reaches the levels in GROUP regime through the group level :
'@d   ColorSectorsAsGroups classifies the groups, then repaints those levels without recomputing them.
'@d   Legend : a level in GROUP regime has no class-bounds item of its own ; the layer gets one item on
'@d   the group level "0" as soon as one of its levels in GROUP regime is shown (the groups key).
'@d   Form (mxUfCtrlEventsHFormatting2>ClrRegm, SyncClassificationControls) :
'@d   - the regime box shows only when the level's sectors span more than one group
'@d     (mxSectorsGroups>DistinctGroupsAtLevel) : one group would paint the level in one flat color ;
'@d   - switching to GROUP asks first when a data coloring is on screen (fill shown, classes colored) ;
'@d   - a level in GROUP regime has its coloring pages greyed, its Text page left alone ;
'@d   - the group level's page stays greyed while no level of the layer is in GROUP regime : its
'@d     colors would paint nothing.
'@d
'@d TWO INDEPENDENT AXES
'@d   Coloring lies upon two different axes, discretization and palette. The two axes do not know each other :
'@d   Combining them is left to the user. Though, the diverging palette puts its neutral in the middle
'@d   of the CLASS COUNT - meaningful for fixed intervals and standard deviation, not for equal intervals.
'@d   > Discretization (data values to classes)
'@d     peFCT_UFFRMT_DSCRETZN_OPTIONS : QUANTILES = 0 / MANUAL / EQUALINTERVALS / FIXEDINTERVALS / STDDEVIATION / CATEGORIES
'@d     routed by the single entry ApplyDiscretization : a new method is one Case more (and a named
'@d     Case, never the Case Else that also catches an unknown value).
'@d     N.B. : - FIXED INTERVALS : pivot + band width + bands per side ; the class count derives (2N).
'@d              They are seeded on the rounded extent of the data (SeedFixedIntervals, RoundStep).
'@d            - CATEGORIES : the distinct values of the level, ordered alphabetically (the only order that
'@d              does not move when data change, so colors survive a recompute), capped at ciMAX_CATEGORIES (12) ;
'@d              the surplus takes the default color. The column is read as-is, text included.
'@d              A category is stored with its type (SetCategoryValue) : a number as a number, a text
'@d              behind an apostrophe. Stored as text, a number would be re-read by the cell in the
'@d              user's locale ("01" back as 1) and match its category no more.
'@d   > Palette (classes to sectors colors)
'@d     peFCT_UFFRMT_CPALETTE_OPTIONS : SEQUENTIAL = 0 (one hue, luminance ramp) / DIVERGING = 1 (two hues meeting on a light
'@d     centre) / QUALITATIVE = 2 (distinct hues), behind the single door LevelColorsCalculation.
'@d     - Ramps are computed in OKLCH, a perceptual space : a lightness step looks equal whatever the hue.
'@d     - A diverging ramp contrasts less than a sequential one at equal class count : its lightness is
'@d       bounded per side. Opposite hues read best for it.
'@d     - A scale = a family (the palette above) x a scheme :
'@d       > a house preset (parameters - start and end hues, contrast, chroma ;
'@d       > no table copied, no licence ;
'@d       > SchemesOfFamily lists them, its default first, PresetParameters holds them) or Custom. Touching a spin
'@d         on a preset turns it into Custom from its own values (AdoptSchemeAsCustom) ;
'@d       > Reverse (_Reversed) ;
'@d       > hues in OKLCH degrees 0-359. The contrast sets the darkest class, never black (cdblOK_DARK_*) ; a sequential ramp's
'@d         lightest class at 0,93 ; a qualitative scale takes a share of each hue's highest chroma (mxMapsDisplayUtils>MaxChroma).
'@d     - The form shows a preview strip (ShowPaletteSwatches) and swatches for the hues and the no-data color.
'@d
'@d FROM A VALUE TO ITS CLASS
'@d   Classifying takes two steps : the discretization computes the level's classes
'@d   (ApplyDiscretization, one routine per method), then each value is placed in one of them. The
'@d   second step has a single procedure, whatever the method : mxMapColoring>ColorBandIndexOfValue -
'@d   the band whose bounds hold the value or, for categories, the value's rank in the category table ;
'@d   0 when nothing fits (a value not numeric, or not a listed category), painted in the default color.
'@d   Sectors call it directly (ColorSectorsAsSectors). Groups call it through GetGroupClassIndex, shared
'@d   by the painting (ColorSectorsAsGroups) and the group legend : a legend that placed a group its own
'@d   way could list it under a class it is not painted in.
'@d   A new method that needs another placement rule adds it in ColorBandIndexOfValue, nowhere else.
'@d
'@d GROUPS
'@d   A group is colored like a sector but paints nothing : level "0" has no shape. The group level
'@d   classifies the groups on their aggregated values and writes their color by GROUPID
'@d   (SetGroupColor - never by rank, ModifyGroups reshuffles) ; the levels in GROUP regime then paint
'@d   their sectors with it (see COLOR REGIME).
'@d   The out-of-group group takes the neutral grey clCOLOR_NOGROUP under a qualitative palette, where
'@d   groups are categories ; under the other palettes it is classified like any group.
'@d   The class count of the group level is capped at the count of groups carrying a value, out-of-group
'@d   bucket included (CountClassifiedGroups). The group legend lists each class followed by its groups
'@d   (mxLegendShapes>AppendGroupsToClassLabels).
'@d   _PaletteType is seeded qualitative at the group level and sequential elsewhere, so both sides of
'@d   the group coloring always take the same branch.
'@d   Doctrine : every color belongs to the pair (sector or group) x sectors layer.
'@d   The group level keys its colors sctClr, like a sector level : the level, not the token, says
'@d   "group". Its page in ufFormatting2 and the page's controls are named grpClr, so a token read on
'@d   such a control name is converted before it reaches the model : GetIDColorTokenFromGroupColorToken
'@d   (form -> model), GetIDGroupColorTokenFromColorToken the other way (sctClr_D01 -> grpClr_D01).
'@d   The model's token is not renamed grp* : it enters the ShapeUID, hence every shape name and every
'@d   backup - every map would have to be migrated to remove a conversion that works.
'@d
'@d ENTRY POINTS
'@d   ColorAllSectors at the first data drawing (mxMap>InitDShpTypesDataDShapes) ; ApplyColoring when a
'@d   level is recolored (then its legend is refreshed and the table saved).
'@d   Form : ufFormatting2, one page per stage ("Classes" / "Colors"). The method parameters sit in a
'@d   tab-less MultiPage whose height derives from the active page (FitClassificationParameters) - a
'@d   MultiPage keeps the height of its tallest page. SyncPaletteControls shows only the controls the
'@d   chosen palette really reads. A reloaded page is put back in accord with the map after the controls
'@d   table has restored it (SyncPageWithModel) : the map's state wins over the saved control values.
'@d   The legend follows any method without change : it reads the stored bounds (see 1.08).
'@d
'@d COMPUTE IS NOT DISPLAY  (the governing pattern)
'@d   A level whose fill is hidden (_FillVisible) or switched to the group regime (_ColorRegime) keeps
'@d   its classification recomputed and persisted : only the rendering is suspended, and the user finds
'@d   their settings intact when coming back. Any option that "turns something off" here must ask whether
'@d   it stops the computation or only the rendering - almost always the rendering.
'@d   Setting a fill color switches the fill back on (COM) : DisplayFill is the last instruction of
'@d   any coloring loop, driven by the model, never a hard-coded True.
'@d   UnColorSectorShapes clears a level's fill without zeroing its colors : they are read back as-is.


'@d#1. Logical structures / 1.11 Partial drawing
'@d
'@d THE DECISION
'@d   One rich multi-level source per territory (municipalities + departments + regions) is imported once ;
'@d   a map draws only the sectors the user checks in the ufMapChoice tree. Mass drawing (35 000
'@d   shapes) is avoided, not optimized. Detection : Sectors.Count < SourceSectors.Count.
'@d
'@d LEVELS ARE ABSOLUTE
'@d   A fragment does not carry levels 1..N of its source : a French department drawn at municipality
'@d   level has no region and no level 1. Nothing in the code may assume that levels start at 1 or run
'@d   without a gap : the level rules are in 1.03 (LEVEL).
'@d
'@d NEIGHBOURS
'@d   A partial drawing may show, in grey, the sectors around it : the unticked siblings of the ticked
'@d   sectors (the other sectors under the same parent, not the geographically contiguous ones), which
'@d   the user may adjust by hand. They are drawn first, as inert land background shapes
'@d   (mxBackgroundShapes>DrawNeighbourShapes, from the wizard's SelectedNeighbourIDs). How the tree
'@d   carries them : 'workflow' 6.2.
'@d
'@d LANDS OUTSIDE THE PERIMETER
'@d   The source's own land background lines (enclaves, surrounding countries, decor) frame a gap around
'@d   a partial drawing : the rest of the source is missing between them and the selection. They are
'@d   therefore offered only when the selection covers the whole source, neighbours included
'@d   (ufMapChoice>IsSourceExtentCovered, see 'workflow' 6.2).
'@d   The lands are not chosen one by one : all the source's land rows are drawn, or none.
'@d
'@d WHAT A FRAGMENT KEEPS
'@d   Geocoding stays available : the calibration aims at the fragment (see 1.07). The limb is ignored
'@d   (see 1.09). The source ocean is preselected whenever the source has one, fragment or not : under a
'@d   fragment, unticking it is the user's call.
'@d   A non-empty selection that retains no sector raises (peERR_ERRHDL_CODENBR_SELECTIONMATCHESNOSECTOR,
'@d   in mxMap>DrawMap) : a partial drawing always keeps at least one sector, and the failure would
'@d   otherwise surface three frames away, on an empty backup table.


'@d#1. Logical structures / 1.12 Data : from the data sheet to the map
'@d
'@d THE MAP IS MADE OF COPIED VALUES
'@d   A drawn map holds no link to its data sheet. Every chart series carries literal values
'@d   (=SERIES(...,{12,7,3},...)), every sector its color, every label its text. mxData, in memory, is
'@d   the one source ; its copy on the backup sheet is read only by LoadMap. So the data sheet is read
'@d   at three moments only : the drawing (mxData>InitDataTable), a modification through ufDataChoice,
'@d   and the refresh (mxMap>UpdateDataAndDShapes) - and every change of mxData must be applied to the
'@d   drawn map, by one procedure.
'@d
'@d APPLYING THE DATA  (mxMap>ApplyDataToMap)
'@d   Called by the refresh and by a modification of the data types. In this order (the shapes watch
'@d   suspended throughout, as every step writes shapes) :
'@d   1. the sector colors (mxMapColoring>ColorAllSectors, >SaveSettingsForColoring) - nothing without a
'@d      colors type ;
'@d   2. every type's max (CalcMaxValueForType) before any series : a bubble series carries the max of
'@d      its type in its sizes array ; then every series (ModifySeriesFormula, the series UIDs read first,
'@d      a formula being rewritten while its collection is walked) and the type's common scale
'@d      (mxDataChart>ApplyCommonScale, one scale per type instance) ; the standalone labels are written
'@d      again from Map>Data, refitted and re-anchored (mxDataShapeLabel>RefreshText : InitText sets the
'@d      model's text only, DisplayText writes it on the shape) ;
'@d   3. the sector labels that show a value (SetText numeric) ;
'@d   4. the legends (UpdateAllLegendTypes) ;
'@d   5. the attributes table, where texts and raw values live (SaveMapShapesAttributesTable).
'@d
'@d A VALUE, AND ITS ABSENCE
'@d   A drawable value is not empty and numeric (mxMapDataSheet>IsDataValue). IsNumeric(Empty) is True
'@d   in VBA : an empty cell must be excluded first, or it reads as 0 and colors
'@d   its sector like a real zero. Anything else - an absent sector included - is the not-defined
'@d   sentinel (mxMapsNumbersUtils>IsNotDefined, see 4.04) : #N/A in a series (mxDataChart>
'@d   SeriesLiteralValue), the marker shown as is in a text (mxSectorShape>SetText, mxMapShapeText>InitText).
'@d
'@d JUDGING A SHEET BEFORE IT IS ADOPTED  (mxMapDataSheet>DataSheetFillState)
'@d   Only the rows keyed by a main sector of the map count. Four verdicts : no key of the map
'@d   (refused), no value at all (refused), some data columns without a value (kept, the columns named),
'@d   filled. The test is the very one InitDataTable applies : a column judged empty is a column that
'@d   would draw nothing.
'@d
'@d COMPARING THE SHEET WITH THE MAP  (mxMapDataSheet>CompareWithMap)
'@d   Over what the map uses only : the columns its tokens point at, their headers, their values for the
'@d   main sectors. A column is found by its header first, its index second :
'@d   |--> the header is there, at the token's index : in place (values compared)
'@d   |--> the header is there, elsewhere : moved - a column inserted or deleted before it ; re-pointed
'@d   |     (DataColumnIndexInSource)
'@d   |--> the header is gone, and the column at the token's index holds the very values the map holds :
'@d   |     RENAMED - the values are the proof ; the header taken over (tokens' DataLabel, the saved
'@d   |     ufDataChoice values)
'@d   `--> the header is gone, and the values differ or the column is gone : structure. A deleted column
'@d         whose neighbour shifted in looks like a renaming by its headers alone : it is never guessed,
'@d         the user is sent to the data types form.
'@d   Flags peFCT_DTASHT_SHTCHGES (NONE 0, VALUES 1, HEADERS 2, STRUCTURE 4, MOVED 8), combined with Or.
'@d   Three readers : the refresh (structure refused, the rest applied), the activation check (below),
'@d   and ufDataChoice, where "no modification" does not refuse a form validated over a changed sheet -
'@d   validating unchanged choices is the repair.
'@d
'@d THE CHECK AT ACTIVATION  (mxMaps>CheckDataSheetAgainstMap)
'@d   When a map becomes active (end of SetActiveMap), a changed sheet is said : values, renamed headers
'@d   or moved columns -> "update now ?" ; structure -> sent to the data types form. A state the user
'@d   declined is kept for the session, per map (key : SelectionPaneKey ; state : mxMapDataSheet>
'@d   UsedDataState, as text - fmodCryptoFunctions takes single-byte text only), and the question comes
'@d   back only when the sheet changes again. No code in the data sheet template : the user's workbook
'@d   would carry VBA.


'----------------------------------------------------------
'
' Design - 2. Physical structures
'
'----------------------------------------------------------


'@d#2. Physical structures / 2.01 Sheet lifecycle (mxMapsSheets)
'@d
'@d ROLE
'@d   mxMapsSheets is the single authority for map-sheet identity and lifecycle held by mxMaps.
'@d   Four responsibilities :
'@d   |--> Identity & codename mapping : sheet type <-> codename prefix, codename <-> visible-name resolution.
'@d   |--> Type predicates : IsAMapSheet / IsAMapSourceSheet / IsADataSheet / IsAGroupsListSheet /
'@d   |     IsAGroupsMatrixSheet / ... and the generic dispatcher IsSheetOfType(codename, type).
'@d   |--> Resolution & existence : the choke-point accessors (see tolerant vs fail-loud).
'@d   `--> Lifecycle : SetNewSheet / CopySheetTo / DeleteSheet / ReplaceSheetContents / SaveAddIn.
'@d   Moving sheets in and out of a library is not here but in mxMapsLibraries (MoveSheetToLibrary,
'@d   CopySheetToActiveWorkbook, see 2.09). mxMapsLibrary may call mxMapsSheets, never the inverse :
'@d   mxMapsSheets owns peOBJ_MTYPES_SHTTYPES, which the library service depends on, and consuming
'@d   peOBJ_MXTPES_LIBROLES back would close a compilation cycle. A mxMapsSheets procedure that needs to
'@d   know a library is misplaced : it moves up to the service, or receives a resolved Workbook.
'@d
'@d SHEET TYPES  (peOBJ_MTYPES_SHTTYPES)
'@d   STANDARDXL / MAP / DATA / MAPSOURCE / MAPSOURCETRANSLATION / GROUPS / GROUPSTRANSLATION /
'@d   GROUPSMATRIX / CODELIST (see 1.025). Each type maps to a codename prefix
'@d   (GetSheetCodeNamePrefixFromSheetType). The serial "0000" (csTEMPLATE_SERIAL) marks the add-in
'@d   template of each type : TemplateSheet(type).
'@d
'@d COMPANION SHEETS ARE POINTED, NEVER DERIVED FROM THE SERIAL, AND LOOKED FOR IN THEIR OWNER'S WORKBOOK
'@d   A map source reaches its translation matrix through its TRANSLATIONSHEET setting, a groups list
'@d   through its translation-sheet metadata cell - and through nothing else. Every sheet gets its serial
'@d   on its own (see CODENAME ATTRIBUTION below) : MapS<n> and MapT<n> belong to different sources
'@d   (MapS0002 may own MapT0006), and a matrix is never paired with a source by its serial.
'@d   A codename is unique within one workbook : a matrix is looked for in the workbook of its owner -
'@d   the source (mxMapSourceSheet>MapTranslationWorkbook), the groups list
'@d   (mxMapsGroupsListSheet>GroupsListTranslationWorkbook), the reference sheet - and nowhere else, when
'@d   read (GetLocalizedMapItemText, 4.03) as when authored (mxMaps>MatrixBeingEditedWorkbook).
'@d
'@d TOLERANT vs FAIL-LOUD RESOLVERS  (a contract that must not be blurred)
'@d   SetSheetByCodeName         -> the sheet, or Nothing   (tolerant : caller decides on absence)
'@d   SetRequiredSheetByCodeName -> the sheet, or fails loud if absent
'@d   SetSheet(name / index)     -> the single choke point for name/index access
'@d   Do not swap a required call for a tolerant one to "avoid an error" : absence is the signal.
'@d   A tolerant resolver is never dereferenced without a guard.
'@d
'@d WHAT A "SOURCE" IS
'@d   There is no registry of known sources : being a map source is living in a library.
'@d   IsAProcessedMapSourceSheet takes the sheet, not a codename - a codename is
'@d   unique within one workbook only - and answers "a source being authored, not yet imported".
'@d
'@d COPY RULES
'@d   - CopySheetTo identifies the copy by a diff of names before / after, never by position :
'@d     Copy After:= the last sheet does not land last when that sheet is hidden.
'@d   - Worksheet.Copy fails (#1004) on a workbook whose only window is hidden - a library - a state
'@d     distinct from the add-in, which has no window and copies fine. CopySheetTo unhides, copies,
'@d     hides again and restores Saved (IsHiddenBehindItsWindow).
'@d   - Copying into a workbook activates it : the previously active workbook is restored.
'@d   All sheet operations are event-guarded : the app-events manager must not react to programmatic
'@d   adds and moves.
'@d
'@d SEAM INVARIANTS
'@d   - Codenames are the stable identity ; visible names are user-facing and volatile -> resolve by
'@d     codename, derive names only for display. A codename survives a copy between workbooks and a
'@d     save to .xlsx - which is also why two workbooks may carry the same codename (see 2.09).
'@d   - Never call ThisWorkbook.Maps from inside mxMaps while it bootstraps : mxMaps reaches its
'@d     members through Me.
'@d
'@d CODENAME ATTRIBUTION
'@d   Serials 0000 to 2999 belong to the sheets shipped with the add-in, drawn maps aside ; a sheet made by
'@d   the user draws its serial at random from 3000 to 9999, free in its workbook (mxMapsSheets>NewUserCodeName)
'@d   and in every library (mxMapsLibraries>NewCodeName). The product library takes the first free
'@d   reserved serial (>NewReservedCodeName). The ranges are a convention, not an identity : no code reads
'@d   the serial of a sheet to know who made it.
'@d   The codename Excel leaves on a copy is not reliable. While the VBA editor has not been opened, the
'@d   sheets of an .xlsx have no VBA module : the copy of a template may take a codename the workbook
'@d   already holds, and the copy of a sheet of an .xlsx has none. CopySheetTo therefore writes the
'@d   codename itself, and NameCopiedSheet does it for a tab the user duplicated.
'@d   |--> SetSheetCodeName : writes the hidden member _CodeName, which needs no trusted access to the VBA
'@d   |    project ; raises CODENAMENOTSET (861) when the sheet does not read the codename afterwards
'@d   |--> OpenHiddenIde : when Excel refuses, the sheet has no module. The VBA editor is opened, which creates
'@d   |    the modules, and hidden at once : a short flash, once per workbook and session. It is never
'@d   |    closed, as a close request sent to it reaches Excel. No modal form may be displayed
'@d   |--> NameCopiedSheet (SheetActivate, WorkbookActivate) : a drawn map is recognized by its backup, any other
'@d   |    sheet by the tab just left ("X" and "X (2)") ; an ordinary sheet is left alone
'@d   `--> NameCopiedMaps (WorkbookBeforeSave) : the maps copied and never activated since


'@d#2. Physical structures / 2.02 Template-copy scheme
'@d
'@d GOAL
'@d   Each add-in sheet must carry a stable CodeName (its identity ; see 2.01). The runtime never touches
'@d   the VBProject, which would force the user to enable "Trust access to the VBA project object model" :
'@d   it copies pre-built template sheets, whose layout and VBA module come with them, and gives the copy
'@d   its codename.
'@d
'@d TEMPLATES
'@d   A template is a sheet with serial "0000" (csTEMPLATE_SERIAL) living in ThisWorkbook (the add-in),
'@d   one per sheet type : TemplateSheet(type) ; IsATemplateSheet = serial "0000" and in ThisWorkbook.
'@d   Templates are inert models, never live maps : LoadMap and SetActiveMap skip them.
'@d   RULE : in another workbook, a "0000" serial is a real sheet, never a template.
'@d
'@d MECHANISM
'@d   |--> mxMapsSheets>SetNewSheet          : a new sheet = blank (event-guarded) or a template copy.
'@d   |--> mxMapsSheets>CopySheetTo          : copies a sheet out ; the copy is identified by name diff
'@d   |                                        and gets its codename (see 2.01).
'@d   |--> mxMapsLibraries>MoveSheetToLibrary / CopySheetToActiveWorkbook : in and out of a library
'@d   |                                        (see 2.09) ; a working copy's codename is free in every
'@d   |                                        library, so the identity seen during authoring is the one
'@d   |                                        that lands in a user library.
'@d   `--> mxMapsSheets>ReplaceSheetContents : refreshes a sheet's content while keeping its identity.
'@d   The codename survives a copy between workbooks and a disk round-trip in .xlsx, without any
'@d   VBProject objects - which is what made the external libraries possible.


'@d#2. Physical structures / 2.03 The map-source sheet
'@d
'@d SHEET'S LAYOUT  (mxMapSourceSheet, one sheet MapS<serial> per source)
'@d   Two blocks share the same rows :
'@d   - the settings, A:C from row 1 : a label of a set of settings in A, the setting's label in B, its value
'@d     in C, one row per member of ceARR_MAPSRC_ROW_DEFSTGS (source and credits, map label, dates, groups,
'@d     background, projection, geocoding, paper, availability, language and translation sheet, taxonomy,
'@d     code spaces, inventory). LoadMapSourceSettingsArray reads column C in one range ;
'@d   - the sectors, from column E : headers on row 1, then one row per sector or continuation row,
'@d     columns ceARR_MAPSRC_COL_SRCDATA (GroupedID, ParentedID, SourceID, parent's ParentedID, short and
'@d     long labels, group, sectors type label, BackgroundType, LonLatRefPoint, BBox, coordinates).
'@d   A setting row is added or removed in A:C only - a whole-row insertion or deletion would shift the
'@d   sectors too - and the enum moves with it, in the add-in template and in every source of every
'@d   library at once : the enum is positional, the settings are read by rank.
'@d   The background rows (ocean, lakes, rivers, land) are sector rows typed by BackgroundType (see 1.09) ;
'@d   For how the import writes them: see 2.04.
'@d
'@d THE SOURCE INVENTORY IS A SETTING, STAMPED AT IMPORT
'@d   SOURCELEVELS and SECTORSCOUNT are written by mxMapSourceSheet>WriteSourceInventory, never
'@d   computed by a sheet formula. Corollary : the catalogue is browsed without reading a single source row,
'@d   so every search attribute must be a setting (see 1.026). A source cut by hand must be re-stamped.
'@d
'@d RULES ON SOURCE IDS
'@d   SourceIDs must be unique across the whole source, all levels (Insee, the French statistics
'@d   institute, uses the same codes for regions and departments -> prefix the upper levels at
'@d   preparation, e.g. R84) ; no source code may contain "_" (the parentedID separator) ; id columns
'@d   in data sheets are formatted as text ("01" would become 1). The derived-ID columns are computed in
'@d   code (WriteDerivedIDs, after SetPaddedIDLength : padding character, per-source width). A cumulative
'@d   ID is verified at preparation, never assumed : an orphan would silently become a head sector. See 4.02.
'@d   Every level declares its code space ("Code spaces" setting) : see 1.023.
'@d
'@d ONE SOURCE = ONE PROJECTION = ONE CONNECTED TERRITORY
'@d   A non-connected territory projected in a regional system stretches the drawn extent (the French
'@d   EPCI, intermunicipal bodies, in Lambert 93 with the overseas departments : 17 158 km wide instead
'@d   of 1 140). An attribute filter is not enough : on a hierarchical source the parent polygon contains
'@d   its own islands - cut geometrically (-clip bbox=). Overseas territories are a family of sources of
'@d   their own.
'@d   Two levels of one source are dissolved from the finest layer (shared arcs : the parent outline is
'@d   the union of its children), never imported from two files.
'@d
'@d ONE READER OF THE PATH SYNTAX (mxMapsSvgPaths)
'@d   mxMapsSvgPaths is the service class of mxMaps reading imported SVG paths ; stateless and map-free.
'@d   mxMapsSvgPaths is the service class of mxMaps reading imported SVG paths ; stateless and map-free.
'@d   VOCABULARY:
'@d     > a path        the source's coordinates text of one sector ; a map source may spread it over
'@d                     several rows
'@d     > its tokens    each letter or number in a path's text
'@d     > its sub-paths the outlines a path draws, one per "m" (the mainland, an island, an enclave)
'@d     > their nodes   the points of a sub-path, in order : a start, then lines and curves. A sub-path
'@d                     is held as an array (of Double), one column per node ; its rows (peOBJ_SVGPTH_NODEROWS)
'@d                     give the node's type, the point it reaches (X, Y, whatever the type) and, for a
'@d                     curve, its two control points.
'@d   THREE READING STEPS:
'@d     MergeCoordRows  a sector's rows -> one path. A "&" row continues the previous one, cut by the
'@d                     length limit of a cell ; an "M" or "W" row starts a sub-path at an absolute point ;
'@d                     an "m" row, written "m x y dx dy ...", is rewritten "W x y l dx dy ..." : glued
'@d                     after another row, "m" would make its first pair relative. Any other row raises
'@d                     (837), since it would vanish from the drawing.
'@d     PathTokens      the path -> its tokens ; a comma and a space both separate numbers.
'@d     PathToSubPaths  the tokens -> the sub-paths, every point absolute. "z" draws the line back onto
'@d                     the start and moves the current point there : a relative "m" after it starts
'@d                     from the start of the closed sub-path.
'@d   ERRORS:
'@d    Errors 834-838 in fmodErrorsFunctions
'@d    An interpretation error says its position and three tokens on each side.
'@d   DRAWFREEFORM:
'@d     mxMapShapesDrawer>DrawFreeForm only hands the points to Excel (BuildFreeform / AddNodes /
'@d     ConvertToShape), and computes the anchor point on the very sub-paths it has just read.
'@d   TRAPS:
'@d     Two path traps : a curve is not its chord - a small territory drawn with two curves would have a
'@d     zero-area chord polygon, so every area, centre or membership calculation reads the outline
'@d     (SubPathOutline, 7 points per curve) ; and Val stops at the first character that does not extend a
'@d     number - Trim$ would glue two numbers across a continuation (LTrim$ at the joins).
'@d
'@d THE ANCHOR POINT  (mxMapsSvgPaths>GetAnchorPoint)
'@d   The point a sector's data shapes are centred on.
'@d   It is computed at drawing, on the sub-paths DrawFreeForm has just read (bComputeAnchor, sector
'@d   shapes only),and not taken from the source's LonLatRefPoint : that point belongs to the full-resolution
'@d   geometry and mayfall outside the drawn, simplified polygon. mxSectorShapes>CreateAllSectorShapes
'@d   stores it on the sector(mxSector>SetSvgAnchorPoint, "x;y", 2 decimals), which the backup keeps (see 2.08).
'@d   The method : the centre of gravity of the largest sub-path ; when it falls outside (a concave
'@d   shape), the pole of inaccessibility (polylabel method, precision 1/20 of the typical width).
'@d   At placing, mxSector>GetSvgAnchorPoint reads it back and mxGeoSheetTransform>SvgToSheet brings it
'@d   onto the sheet : that affinity needs only mx-fragment-svgbox, which every drawing writes, wiki
'@d   sources included. The point must exist - every drawn sector has one - and a missing or malformed
'@d   one raises rather than fall back on a box centre. A group's anchor is the centre of its box.
'@d   A sector without area raises (error 838).


'@d#2. Physical structures / 2.04 SVG import chain (mapshaper -> map source)
'@d
'@d WHAT IT IS FOR
'@d   In MapeXlsm, a map is drawn from SVG path text, sector by sector, stored in a map-source sheet (see 2.03),
'@d   and not directly from geographic data. The import chain turns a provider's file into such a sheet, once.
'@d   Mapshaper, an external tool, does the geography - projection, simplification, the levels of a source - and
'@d   writes in one coordinate frame an SVG of the sectors, a CSV of their labels and reference points,
'@d   and the '-info' blocks the import reads to georeference the source (see 1.07). A ready-made SVG, such as
'@d   a wiki map, may be imported as well, within what the import accepts.
'@d   Once the sheet is finalized in a library, nothing reads the SVG again : maps are drawn from the source sheet alone.
'@d
'@d THE IMPORT CHAIN
'@d   |--> provider file (shapefile / GeoJSON : Natural Earth, EuroGlobalMap, IGN - the French mapping agency...)
'@d   |--> Mapshaper -> SVG + labels CSV + -info blocks
'@d   |--> import in an Excel worksheet -> MapS<serial> source sheet (see 2.03)
'@d   |--> controls and test drawing
'@d   `--> import in a MapeXlsm library (FinalizeMapSource, see 2.09 and 'workflow' 3.2).
'@d   Class boundary : mxMapsSvgImport parses (Maps-level service, stateless : ImportSvgToMapSource,
'@d   ReadLabelsCsvUtf8, SVG path normalization, bounds / proj parsing, annotations), the source sheet
'@d   writes (mxMapSourceSheet>WriteRows, sole consumer of the private column enums). No regex and no
'@d   external reference : Mac-safe.
'@d
'@d WHAT THE IMPORT ACCEPTS
'@d   One path per sector, its code in its id attribute - what Mapshaper writes with id-field. Checked at
'@d   the pick by mxMapsSvgImport>CheckSvgFormat : refused with no path id at all, or when editor ids
'@d   ("path" + digits, Inkscape) reach 10 % of the ids - a Mapshaper export has none, a map edited in
'@d   Inkscape far more ; warned for paths without id, shapes other than paths, transforms it cannot
'@d   apply, and codes at another depth than the rest of the file - a Mapshaper file holds one level, so
'@d   all its codes share one depth, their parents sitting in the other files.
'@d   Transforms are applied : PathMatrices composes each path's own transform with its groups', and
'@d   TransformPath applies it - the whole matrix to absolute pairs, its linear part to relative ones ;
'@d   an arc, or H/V under a rotation, is left as written and counted. A file without "transform=" is
'@d   not walked at all : a Mapshaper export comes out byte for byte.
'@d
'@d TWO WAYS TO RUN MAPSHAPER
'@d   > Manual flow (user and dev feature) : the user runs Mapshaper and hands the outputs to the assistant
'@d     (mxMapsSvgImport>ImportSvgInteractive).
'@d   > Industrial flow (dev only) : xdevImportSVG pilots Mapshaper from VBA, driven by the arg sheet (see 2.05).
'@d   It stays out of the User build : a macro that writes a script and launches PowerShell is the behavioural signature of malware.
'@d
'@d COMMAND RULES (learned the hard way)
'@d   -each before -proj persists WGS84 values as attributes (mx_refpt innerX/Y, mx_bbox) ;
'@d   -rectangle (any geometry creation) works in the dataset's current CRS -> create in degrees
'@d   before -proj, then project everything (-proj ... target=*) - the ocean and the limb layers alike.
'@d   JS strings (-filter) in 'single quotes' (PowerShell eats doubles) ; comma lists between "..." ;
'@d   -o has no fields= option (use -filter-fields). Labels CSV : ";" separator, name last (only
'@d   possibly-quoted field), 4 columns code,ctr,bbox,name.
'@d   -simplify runs after -each : CENTROID / BBOX describe the unsimplified geometry, which is why they
'@d   are no calibration reference (see 1.07). A .shp is read directly by -i (accents included when
'@d   the .cpg says UTF-8).
'@d
'@d WHAT THE IMPORT ANNOTATES (in the source's projection info)
'@d   mx-drawn-extent  projected extent of what is really rendered (ComputeDrawnProjectedBounds) ;
'@d   mx-drawn-svgbox  its SVG antecedent, measured on the land layer of the SVG actually imported :
'@d                    the pair gives the projected <-> SVG affinity (see 1.07) ;
'@d   mx-limb-extent   the projection limb, from the dropped mxlimb layer (see BACKGROUND LAYERS AT IMPORT).
'@d   SvgContentBounds keeps the exponent of scientific notation (1e-5) in one token : split, it
'@d   shifted the bbox and the X/Y alternation of the path.
'@d
'@d BACKGROUND LAYERS AT IMPORT  (the rows 1.09 draws)
'@d   One Mapshaper run, two SVG outputs in the same coordinate frame : land.svg (the sectors) and
'@d   combo.svg (every layer). The import reads the sectors from the first and the background rows from
'@d   the second, each layer recognised by its sentinel id :
'@d   - ocean : either a -rectangle created in degrees before -proj (see COMMAND RULES), for background
'@d     modes 2 and 4, or an OCEAN overlay of the arg row, for a regional source whose limb would dwarf
'@d     the land ; both are tagged __OCEAN__. The build refuses a row that declares both (error #933), and the
'@d     import refuses a second ocean path (error #839) : the drawing handles the ocean as a single shape ;
'@d   - overlays (lakes, rivers, neighbour land) : one named -i layer per overlay of the arg row (see 2.05),
'@d     tagged __<TYPE>__ ;
'@d   - limb : the mxlimb layer, a whole-globe rectangle created before -proj and reprojected with the
'@d     rest, measured by a -info then dropped before any -o. It is written as mx-limb-extent unless wider
'@d     than dblLIMBMAXRATIO times the drawn extent (a regional or divergent projection).
'@d   Each sentinel becomes one logical background row, BACKGROUNDTYPE set, its sub-paths separated by a
'@d   space - glued, a "Z" and the next "M" read as the unknown token "ZM" - and split over continuation
'@d   rows by AddBackgroundRows when it exceeds a cell. The labels of the background rows (ocean, lakes,
'@d   rivers, land, frame, and their level label) are the keys PJT_LAYERIDS_OBJ_LBEL_*, read in the map
'@d   language, in 1033 when the strings table lacks it (mxMapsLocalizer>GetText).
'@d
'@d DIAGNOSIS
'@d   The Mapshaper artifacts live in %TEMP% (mx_info.txt, mx_combo.svg, mx_src.svg, mx_labels.csv) :
'@d   inspect there before suspecting the VBA (a combo with the right group and sentinel counts clears
'@d   the whole mapshaper side).
'@d   N.B : Open For Binary on a missing file creates it empty -> ReadFileUtf8 returns "" silently ;
'@d   the Dir$ guard upstream is what fails loud. A Natural Earth .dbf is padded with NUL, not with spaces.


'@d#2. Physical structures / 2.05 Scripted source import (the arg sheet and xdevImportSVG)
'@d
'@d   DEV ONLY - xdevImportSVG is excluded from the User build, deliberately : a macro that writes a
'@d   script and launches PowerShell is the behavioural signature of malware (AV / EDR, corporate macro
'@d   policies). End users take the manual flow (see 2.04).
'@d
'@d ONE ARG ROW = ONE SOURCE
'@d   The "arg" sheet drives everything. BuildSourcesFromArgSheet processes each row flagged Build? :
'@d   template copy -> ex-wizard settings -> mapshaper build -> import -> controls and test draw chained
'@d   automatically - one row at a time (TestingMap is unique) ; only the final import into a library
'@d   stays manual. Columns (enum ceRNG_SVGIMP_COL_ARGMTS, 26) :
'@d     Build?(x) | target sheet (checked against the naming grammar, see 'workflow' 7.7) | codename of
'@d     its source | label | GeoJson - a path from the geodata root (xdevImportSVG>GeodataRoot) |
'@d     -filter JS | id field | EPSG or +proj= | levels "N0|N1|..." | name field | simplify (optional -
'@d     empty = none, no forced default) | background = the mode as an integer (peOBJ_MTYPES_BGSMODES) |
'@d     debug | source | licence | attribution | source last modified | taxonomy node ID | map language
'@d     (a short code -> LCID via ArgLangLCID, or SrcLang for a multilingual source) | dynamic groups (x) | paper |
'@d     orientation | translations "FIELD:LANG|..." (empty = no matrix) | overlays
'@d     "TYPE;path[;filter]|...", TYPE in OCEAN, LAKE, RIVER, LAND (";" : a Windows path carries ":") |
'@d     group field (static groups read from a field - legacy, see 1.02) |
'@d     code spaces (mandatory, every one in the reference data : the row fails before mapshaper
'@d     runs otherwise, see 1.023)
'@d
'@d THE PILOTED COMMAND (BuildSourceFromGeoJson)
'@d   Writes a .ps1 and runs "$env:APPDATA\npm\mapshaper.cmd" by full path (Excel's path is frozen at
'@d   startup) ; captures land.svg [+ combo.svg] + a 4-column labels CSV + the -info blocks. Skeleton,
'@d   in order : -i [+ one named -i layer per overlay] -> -each id + mx_refpt/mx_bbox (WGS84 values,
'@d   before proj) -> -info (lat/long bounds) -> [-rectangle "bbox=-180,-90,180,90" name=ocean]
'@d   [+ the whole-globe mxlimb rectangle] -> -proj <epsg> densify target=* -> -target land
'@d   [-simplify keep-shapes] -> -info (proj4 params ; the limb measured, then dropped before any -o)
'@d   -> [sentinel tags __OCEAN__ / __<TYPE>__] -> -o svg land [-o svg combo target=*] ->
'@d   -filter-fields "id,mx_refpt,mx_bbox[,name]" -> -o csv. The order of the -info blocks matters :
'@d   ParseMapshaperProjectedBounds takes the second "Bounds". Quoting rules, geometry-before-proj
'@d   and the id rules : see 2.04 and 2.03.
'@d
'@d TRANSLATION MATRICES, AUTOMATED
'@d   The translations column drives a TSV export per language field ; after the import,
'@d   BuildTranslationMatrixForImportedSource runs CreateTranslationMatrix silently and prefills the
'@d   LongLabels per language (short code -> LCID : ArgLangLCID) in the draft (resolved by its own
'@d   codename, in its own workbook) ; the matrix is created when the draft is imported.
'@d   Limit : the seed skips the sectors whose code a list holds, so FillMatrixFromTsv finds no row for
'@d   them and prefills nothing there : a territory's name goes in its issuer's code list.
'@d
'@d DIAGNOSIS
'@d   The artifacts live in %TEMP% (mx_info.txt, mx_src.svg, mx_combo.svg, mx_labels.csv) : inspect
'@d   there before suspecting the VBA. ReadFileUtf8 is silent on a missing file (the Dir$ guard upstream
'@d   fails loud) ; every new mapshaper output file must be added to the Kill purge list.


'@d#2. Physical structures / 2.06 Backup (native, language-independent)
'@d
'@d WHERE
'@d   A drawn map persists itself inside its own map sheet : mxMapBackupSheet wraps that sheet
'@d   (BackupSheet, resolved by codename) and writes to far-off cells (rows 600 and 5000) so the
'@d   backup never collides with the visible map. Everything a map needs to be reloaded lives there,
'@d   and HasMapBackup tells a drawn map from a fresh template copy.
'@d
'@d WHAT (one block per concern, each a gpcTable anchored by a GetTopLeftCell* getter)
'@d   sectors / groups / data / data-shape types / geocoded / coloring settings / group-calc settings
'@d   / legends / MapShapes attributes, plus the userform controls state (ufFormatting2, ufDataChoice).
'@d   Save/Load pairs : SaveTable* / LoadTable* (+ DeleteTable* for the volatile blocks).
'@d   Blocks are packed horizontally and vertically : a table read stops at the first gap (contiguous
'@d   block contract), never "at the last non-empty cell below".
'@d
'@d ONE RULE BOUNDS A TABLE ON A SHEET  (fmodRangesFunctions)
'@d   The columns are the run of non-empty headers (LastRunColumn), the rows go down to the first row
'@d   empty across the whole width of the block (LastBlockRow, InitRow - 1 when empty). Never End(xlDown)
'@d   / End(xlToRight) from a cell : a hole cuts the table, and from a lone cell the jump lands on the
'@d   next block or the sheet edge. GetBlockAsArray always returns a 2D array, one cell included, and
'@d   lifts an AutoFilter only when one filters (FilterMode).
'@d   The blocks of row 600 are glued, with no empty column between them (ceRNG_BACKUP_COL) : they are
'@d   never bounded by their header run, they pass their own width.
'@d
'@d A TABLE THAT SHRINKS (gpcTable)
'@d   A table written shorter than its previous block must not leave old rows that LoadMap would read
'@d   back. gpcTable keeps the extent of the last block it wrote or read (HeightOnSheet,
'@d   WidthOnSheet, set by ToSheet and FromSheet) and ToSheet clears it first (ClearOnSheet).
'@d   Contract: The instance that read or wrote a block rewrites it - a New gpcTable clears nothing.
'@d   So the owners keep the table they loaded (coBackupTable : mxSectors, mxMapLabels, mxSectorsGroups,
'@d   mxDataShapeTypes, mxLegendShapes, mxGeoCodedShapes, ufDataChoice) and the Init* procedures empty
'@d   it (Clear) instead of recreating it. mxData implements gpcTable and relays both properties.
'@d   Three tables may be empty by the user's choice - data, group-calculation settings, legends : they
'@d   call ClearOnSheet without ToSheet. The others are written by the code, and an empty one raises.
'@d
'@d TWO SETTINGS BLOCKS, TWO OWNERS
'@d   Map setup (ceRNG_BACKUP_ROW_MPSETUP) - what belongs to the source : its identity (codename,
'@d     library UID, folder, file), label, description, credit / licence / attribution, dates,
'@d     translation-sheet codename, projection info... Save / LoadSettingsMapSourceSettings.
'@d     It is what makes a map self-contained (see 2.08).
'@d   Project flags (ceRNG_BACKUP_ROW_PROJECT) - what belongs to the drawing : userform save counters,
'@d     map language, paper size / orientation / legend zone, background choice, inland waters, sector
'@d     labels, groups static / list sheet / defined, geocoding... Save / LoadFlagsProjectFlags ; the
'@d     page setup is delegated to Save / LoadSettingsMapLayout, the Load mirroring the Save.
'@d     DrawMap saves the flags, so a map reloaded without passing through a form keeps its choices.
'@d   Rows are appended at the end of their enum : an empty cell of an older map reads as the default.
'@d
'@d IN-SYNC BY CONSTRUCTION
'@d   No defensive rebuild at Load : every modification Saves immediately, so Save and Load stay in
'@d   sync by construction. Load reads the blocks back into gpcTables ; it never recomputes them.
'@d   Whoever creates attribute rows saves them in the same move (SaveMapShapesAttributesTable).
'@d
'@d THE STORED SOURCE IDENTITY IS A CONSTRAINT
'@d   The backup stores the source identity as its legs (codename, library UID, folder, file). At
'@d   load, the map is rebound on the map source sheet actually found ; when the stored legs no longer describe
'@d   it (library renamed, moved, replaced), mxMap>SourceIdentityIsStale is true and
'@d   mxMaps>NotifyStaleSourceIdentity offers to refresh the backup (mxMapBackupSheet>SaveSourceIdentity,
'@d   from the live resolution). The load itself never rewrites anything : a settings change belongs
'@d   to a save, not to a load. A stored UID that resolves nowhere means "not found", never the first
'@d   homonym ; the codename-only fallback is reserved to maps older than the composite key (see 2.09).
'@d
'@d NATIVE -> LANGUAGE-INDEPENDENT
'@d   The backup stores native text, never localized strings :
'@d     Sectors : the native Default* labels.
'@d     Groups  : the labels the descriptor calls for - native for a matrix label, as typed for a user
'@d               label, none for an add-in label - and the descriptor (LabelStore) in its own column,
'@d               ceRNG_BACKUP_COL_GROUPS_LABELSTORE.
'@d   Consequence : a map drawn in FR and reopened in EN comes out in EN (if the translation matrix has
'@d   the column) -> language is resolved on read, never frozen in the backup (see 4.03).
'@d
'@d *** coherence landmines - block column enums ***
'@d   Each block's column layout is a private enum (ceRNG_BACKUP_COL*) that must match the order it
'@d   mirrors :
'@d   |--> attributes block : ceRNG_BACKUP_COL must match peTBL_LSKEYS_MSHPATTS (see 2.07) ;
'@d   `--> legends block    : the ceRNG_BACKUP_COL_LEGENDS_* members must match the list names of the
'@d         legends table built by mxLegendShapes, in the same order.
'@d   These list enums are 1-based (gpcTable keys are 1-based). Inserting a column shifts every
'@d   following block and invalidates existing backups : append only.
'@d
'@d GUARD  (mxMapBackupSheet>IsBackupEndangered)
'@d   The backup lives on the map sheet itself, from row 599 down : columns deleted or inserted above
'@d   it would shift it whole, and the map would no longer reload. Two rules, checked on every sheet
'@d   change (mxAppEventsManager>coAppEvent_SheetChange) : R2 the target
'@d   touches the reserved rows (599 and below) ; R1 the guard row 599 is no longer whole
'@d   (WriteBackupGuardRow, BackupGuardWidth), the mark of a shift from above. The change is undone
'@d   (Application.Undo) and the user told ; the echo of a cut-and-paste (two events) is recognised by a
'@d   photograph of the last undone target (IsEchoOfLastUndo). The backup's own writers run with events
'@d   off (gpcEventsSuspension, a scope guard). No Application.OnTime in the project.
'@d   The backup is read by rank : renaming a list breaks nothing, inserting a column shifts every block on
'@d   its right and makes the backups already written unreadable. A save that must hold a drawing's
'@d   computation runs after it (DrawMap : Sectors.SaveToSheet after CreateAllSectorShapes, for
'@d   SvgAnchorPoint, see 2.08).


'@d#2. Physical structures / 2.07 Shape attributes table
'@d
'@d  WHAT
'@d    Every map shape's formatting is captured in one gpcTable keyed by peTBL_LSKEYS_MSHPATTS
'@d    (mxMapShapes) : 33 attributes, one list-key each, 1-based. InitMapShapesAttributesTable
'@d    builds the parallel string names in the same order ; this table is what gets persisted to the
'@d    backup and reloaded (see 2.06).
'@d
'@d  THE 33 ATTRIBUTES  (enum order = table-key order = backup-column order)
'@d    1 TEXT, 2 RAWVALUE, 3 TEXTVISIBLE, 4 ISTEXTNUMERIC, 5 DIGITSCOUNT, 6 ISNUMBERFORMATINPERCENT,
'@d    7 NUMBERFORMAT, 8 WORDWRAP, 9 FONTCOLOR, 10 FONTSIZE, 11 FILLVISIBLE, 12 FILLCOLOR,
'@d    13 LINECOLOR, 14 LINEVISIBLE, 15 POSITION, 16 SHOWBUBBLESIZE, 17 SHOWCATEGORYNAME,
'@d    18 SHOWLEGENDKEY, 19 SHOWPERCENTAGE, 20 SHOWSERIESNAME, 21 SHOWVALUE, 22 POSITNP, 23 POSITNV,
'@d    24 POSITNH, 25 OFFSETV, 26 OFFSETH, 27 ISSCTLABLVISIBLE, 28 ISSCTVLUEVISIBLE, 29 SCTLABELSETTING,
'@d    30 SCTVALUEFONTSIZE, 31 SCTVALUEFONTCOLOR (the value part of a sector's text, 1.042),
'@d    32 FILLTRANSPARENCY, 33 LINETRANSPARENCY (data labels only : they are destroyed when hidden ;
'@d    shapes, points and titles keep theirs in Excel)
'@d
'@d  RELOAD CATEGORIES  (peFCT_UFRLDA_CATGRIES_OPTIONS, mxMapShapes - bitmask, combine Or / test And)
'@d    Each of the 33 attributes maps to exactly one category, so ufReloadShapesAttributes can reload a
'@d    chosen subset :
'@d    FONT = 1          FONTCOLOR, FONTSIZE
'@d    TEXT = 2          TEXT, RAWVALUE, ISTEXTNUMERIC, DIGITSCOUNT, ISNUMBERFORMATINPERCENT, NUMBERFORMAT, WORDWRAP
'@d    FILL = 4          FILLVISIBLE, FILLCOLOR
'@d    LINE = 8          LINEVISIBLE, LINECOLOR
'@d    POSITION = 16     POSITNP/V/H, OFFSETV/H, POSITION (label)
'@d    VISIBILITY = 32   TEXTVISIBLE, ISSCTLABLVISIBLE, ISSCTVLUEVISIBLE
'@d    LABELCONTENT = 64 SHOW* (Value, Percentage, SeriesName, CategoryName, LegendKey, BubbleSize)
'@d
'@d  ROW KEYS
'@d    A row is keyed by the UID of what it formats, and that UID always ends with a token (see 1.04) :
'@d    |--> a shape        : its ShapeUID ;
'@d    `--> a series label : <series UID>_<point index>, one row per point of the series.
'@d
'@d  PURGING A TOKEN  (mxMapShapes>RemoveTokenFromMapShapesAttributesTable)
'@d    When a token goes - its data removed, its chart moved to another family, the sector labels
'@d    deleted - its rows go with it, in both key forms at once : a key that ends with the token, or that
'@d    holds it before "_<point index>". Tokens are fixed-width, so neither test matches a neighbouring
'@d    token. The purge goes by token, never by type part : every series of one chart family shares the
'@d    type part (_barCht), and purging by it would empty the other series (see 1.04, THE INSTANCE IS THE
'@d    IDENTITY OF A SERIES).
'@d
'@d  WHAT THE TABLE DOES NOT HOLD : THE FILL OF A CHART
'@d    The table holds what a text carries : its text, number format and font, the fill and line of its
'@d    box (for a sector, the sector itself), its label content, position and visibility. The fill of a
'@d    bar, a slice or a bubble belongs to no text : it lives in the chart only, and Excel saves it with
'@d    the workbook. Deleting a series and adding it back loses that fill for good ; this is why a
'@d    chart-type change within one family keeps the series instead of rebuilding it (see 'workflow' 6.3).
'@d
'@d  *** coherence landmine - the triple-linked contract (mxMapShapes) ***
'@d    Three parallel lists must share the exact same order ; change one, change all three :
'@d    |--> peTBL_LSKEYS_MSHPATTS          the enum (the key order)
'@d    |--> InitMapShapesAttributesTable   the parallel string names (mxMapShapes)
'@d    `--> ceRNG_BACKUP_COL               the persisted backup columns (mxMapBackupSheet)
'@d    All three are 1-based (gpcTable keys are 1-based). Adding an attribute = add the enum member,
'@d    its string, its backup column, and fold it into one peFCT_UFRLDA_CATGRIE_* category.


'@d#2. Physical structures / 2.08 Self-contained map : what a drawn map keeps
'@d
'@d    A drawn map must survive the deletion of its source. Three subjects are carried by the
'@d    map's backup, independent from the source sheet :
'@d      ProjInfo            (geocoding new points on an existing map),
'@d      the translation-sheet codename,
'@d      the audit block     (Source / Licence / Attribution / SourceLastModified /
'@d                           AddingDate / LastModified / Description).
'@d    Mechanics : an MPSETUP row block on the backup sheet + mxMap properties (set at draw
'@d    time from the source) + Save / Load in the MapSettings block + facade getters on
'@d    mxMapSourceSheet : If Len(Me.SourceSheetName) = 0 Then read Me.Parent.<prop> (the map)
'@d    Else read the source - callers unchanged.
'@d    The source remains the authoring origin.
'@d    Per-sector geography is kept as well, in the SectorsOnMap block (mxSectors>SaveToSheet, >Load) :
'@d      LonLatRefPoint  the source's inner point, "innerX;innerY" in degrees : a pole of
'@d                      inaccessibility of the full-resolution geometry ;
'@d      Bbox            the sector's bounds, "W;S;E;N" in degrees, measured before projection ;
'@d      SvgAnchorPoint  where the sector's data shapes are centred, "x;y" in SVG units (2.03).
'@d    The first two are copied from the source sheet (mxMapSourceSheet>InitSourceSectors). The anchor
'@d    point comes from the drawing, and the source does not hold it : the map must survive its source,
'@d    and reading it back from Shape.Nodes would cost COM calls on every shape. The sectors are
'@d    therefore saved after the sector shapes are drawn (mxMap>DrawMap, see 2.06).
'@d
'@d A DRAWN MAP IS A PHOTOGRAPH, EXCEPT FOR ITS LANGUAGE
'@d   A map keeps what drew it : its geometry, its groups (copied into the map), its settings, and its
'@d   label table (mxMapLabels>Load : no library is needed to display a drawn map). Changing a groups
'@d   list, a source's default settings or its labels therefore changes nothing on an existing map, not
'@d   even when it is reopened. One exception, accepted and written : changing the map language rebuilds
'@d   its label table from the source as it stands that day (mxMap>RelabelMap -> mxMapLabels>Build),
'@d   corrections included. The two alternatives - a pure photograph (every language kept at drawing
'@d   time) or a live link (the source re-read at every opening, hence the library required) - are
'@d   projects, set aside for the publication. The rule is written once, in the user documentation, and
'@d   the tooltips point to it.


'@d#2. Physical structures / 2.09 Map-source libraries
'@d
'@d WHY
'@d   Sources, their translation matrices and their groups lists live in ordinary .xlsx libraries
'@d   outside the add-in, never inside the .xlam, for four reasons : replacing the add-in must not destroy the user's
'@d   sources, an import must not rewrite the add-in (p-code corruption risk), a huge source weighs
'@d   tens of MB Excel would load at every start, and data licences (IGN, Eurostat, Natural Earth) stay
'@d   apart from the code. One switch point : the source resolver.
'@d
'@d TWO CLASSES
'@d   mxMapsLibraries (service)  : where the libraries are, which one answers, sheets in and out.
'@d   mxMapsLibrary   (one file) : its identity, folder and file ; how to open, read without opening,
'@d                                stamp, save and close itself.
'@d
'@d ROLE IS NOT IDENTITY
'@d   The role (peOBJ_MXTPES_LIBROLES) says who maintains the library, hence who may write :
'@d     REFERENCE = shipped with the add-in like PRODUCT, but holds reference data, not sources : the maps
'@d               taxonomy, the reference data and the code lists (MapeXlsm_References.xlsx).
'@d               Its own file, versioned apart from the sources ; read-only, never a target.
'@d     PRODUCT = shipped with the add-in (official sources, provided lists), might be replaced at
'@d               each version, read-only for the user ;
'@d     USER    = the user's imports, never touched by an update. There may be several (local,
'@d               portable, network) : a role is not an identity.
'@d   Resolution order : USER, then PRODUCT, then REFERENCE (mxMapsLibraries>Discover).
'@d   The identity is intrinsic : a marker sheet (csLIBTECH_SHEET, "MxLibTech") holding a generated
'@d   UID, the role and a schema version - never the path or the file name - plus, on the two shipped
'@d   libraries, the release version (row 4, stamped by the build, see 2.10). A renamed or moved library
'@d   stays itself ; a stranger .xlsx dropped beside them is not one.
'@d   The marker constants are twinned in mxMapsLibrary and mxMapsLibraries (a Public Const of a class
'@d   module is not visible from outside) ; csFILENAME_PRODUCT and csFILENAME_REFERENCE are twins of the
'@d   build tool's constants.
'@d
'@d FINDING THEM
'@d   A folder registry (kept in the default user library, so it survives an add-in replacement) plus a
'@d   file-name prefix ("MapeXlsm_*.xlsx") narrow the candidates ; the marker decides (Discover,
'@d   RegisteredFolders, AddRegisteredFolder). The list is a session cache : Refresh after any file
'@d   manipulation on disk, or the probes answer from memory.
'@d   A folder is registered by the user and can be removed (RemoveRegisteredFolder - the
'@d   files are never touched). A folder holding a second copy of a shipped library is refused before
'@d   anything is written (ShippedConflictsIn) : registered, it would make every discovery raise.
'@d   The discovery keeps its findings : folders searched, candidates rejected (no marker, or
'@d   a role it cannot read - never counted as USER), libraries per role - filled before its duplicate
'@d   guards raise (two PRODUCT or two REFERENCE libraries), so mxMapsInstallation can report them (see 2.10).
'@d   Bootstrap : only the default USER library is minted when absent (DefaultUserLibrary). A missing
'@d   PRODUCT library is an informed refusal at import time, never an empty one minted in silence that
'@d   would capture the next imports. Nor is a missing REFERENCE library minted : the first read of its
'@d   sheets fails loud (RequiredSheetByCodeName).
'@d
'@d USER SETTINGS AND BOOTSTRAP
'@d   The add-in holds no state : the User build never saves it (ThisWorkbook>Workbook_BeforeSave cancels
'@d   unless ThisWorkbook>IsSavable) and its tech sheet is gone. The durable user settings live in the
'@d   default user library, beside the folder registry : the value of a peOBJ_MXTPES_LIBSTNGS member is its
'@d   MxLibTech row (rows 1-3 the marker, LANGUAGEID = 5, rows 10-24 the registry).
'@d   mxMapsLibraries>ReadUserSetting reads closed (ReadCell, bAllowOpen:=False) : it runs at opening and
'@d   after every VBA reset, so it never opens nor mints the library - a closed empty cell answers 0, which
'@d   ReadCell would otherwise resolve by opening the file. >SaveUserSetting mints the library when absent,
'@d   opens it hidden, formats the cell Text before writing the value, and saves it (a read-only library
'@d   raises).
'@d   BootstrapUserFolder : the library holding the registry and the settings cannot be found through them,
'@d   its place is a convention. User build : the user's own folder, %APPDATA%\MapeXlsm, beside the licence
'@d   (fmodFilesFunctions>GetPersonalDir) - removing the add-in's folder leaves it whole. Dev build : beside
'@d   the add-in, so that a dev session never writes in the user's own file. On Mac : beside the add-in too.
'@d   The IRibbonUI pointer is no setting : it lives in the Excel process environment ('workflow' 1.1, 1.2).
'@d
'@d READING WITHOUT OPENING
'@d   mxMapsLibrary>ReadCell / ReadRange read a closed workbook through Application>ExecuteExcel4Macro,
'@d   a TEXTJOIN bringing a whole range back in one COM call. Probing a file opens nothing : a ribbon
'@d   refresh answers without opening a single library - and without firing the application events,
'@d   which would re-probe the files and loop.
'@d   Traps : function names in English and commas whatever the locale, doubled apostrophes in the path,
'@d   an empty cell reads as 0, and not every worksheet function accepts a closed external reference. When the
'@d   Excel 4.0 call itself is refused (a policy, an antivirus, a bracket in a folder name), ReadRange opens the
'@d   file read-only, events off, reads it and closes it  ; the Trust Center "Excel 4.0 macros" box does not refuse it.
'@d   A library that must really open (mxMapsLibrary.Workbook) opens hidden, events off, EnableEvents and
'@d   ScreenUpdating captured at entry and restored on both exits - and read-only for the two shipped
'@d   libraries in the User build (OpensReadOnly).
'@d
'@d THE IDENTITY OF A SOURCE
'@d   <LibraryUID, CodeName> : a codename is unique within one workbook only. Two copies of a library
'@d   share their UID, and both are legitimate, so the list key used to identify a library carries four legs -
'@d   UID | folder | file | codename (MakeMapSourceKey / GetMapSourceKeyComponents) - while the
'@d   persisted key stays the UID, which must survive a rename. A list key is not a persistence key.
'@d   Resolution : SheetByKey (the exact pair), SheetByFullKey (a stored identity), SheetByCodeName
'@d   (first match, tolerant) / RequiredSheetByCodeName (fail-loud), LibraryOfSheet / LibraryOf (the
'@d   library, or its role, of the workbook a sheet lives in ; 0 = the add-in).
'@d   Three rules follow :
'@d   |--> a stored UID is a constraint. When a map names its library, its source is looked for in that
'@d   |    library only (SheetByKey) : not found means not found. Falling back on the codename would
'@d   |    return the first homonym across the libraries, user library first, and silently rebind a
'@d   |    product map onto a user source. The codename-only search serves maps without a UID (see 2.06) ;
'@d   |--> an identity is set whole, from the sheet itself : mxMapSourceSheet>SetSourceSheetIdentity
'@d   |    writes the library UID, the codename and the visible name, then caches the sheet. Setting
'@d   |    the codename alone makes SourceSheet resolve again, and with two libraries carrying that
'@d   |    codename it may answer the wrong one ;
'@d   `--> a source sheet is reached through mxMapSourceSheet>SourceSheet, and its library through
'@d        SourceSheet>Parent - never through ThisWorkbook and a sheet name : a source lives in a
'@d        library, not in the add-in.
'@d
'@d WRITING : THE PRODUCT IS READ-ONLY, THE WAY IS DERIVATION
'@d   Editing a PRODUCT source never overwrites it : the edited copy lands in a USER library under a
'@d   new codename, as a distinct source beside the original, and maps already drawn stay on the
'@d   original. FinalizeMapSource overwrites in place only when the original lives in the target
'@d   library ; otherwise it takes the creation path (see 'workflow' 3.2). Translation matrices follow the
'@d   same rule (mxMapsTranslationAuthoring>IsUserEditable) and are carried over to a derived copy
'@d   (DeriveTranslationMatrix).
'@d   MoveSheetToLibrary moves an authored sheet in (TargetRole) ; CopySheetToActiveWorkbook spawns a
'@d   working copy whose codename is free in every library (NewCodeName).
'@d   Groups lists follow the same rule : modified through a working copy, saved over a
'@d   writable original or as a new list (see 1.021, modifying).
'@d   A library shown for hand editing keeps the MapeXlsm tab : the groups whose commands work
'@d   on ActiveWorkbook hide (mmodCustomRibbon>IsLibrarySheetActive), and grLibrary, labelled after the
'@d   role ("My library", "Product library (read-only)"), offers Hide - HideLibraryAfterEditing asks to save
'@d   a changed writable library first ; "No" discards nothing, the library stays open and CloseLibrary
'@d   saves it at shutdown - and Save, shown only where a save can succeed.
'@d   LibrariesVisible (dev) and ShowLibraryForEditing (one user
'@d   library, by its full path - never "the first USER library") show them.
'@d   The two shipped libraries are read-only in the User build : a user who shows one
'@d   (View > Unhide) is warned once, and it closes without saving (WarnShippedLibraryShown /
'@d   GuardShippedLibraryOnClose) - Excel would otherwise offer Save As, and a copy saved beside the
'@d   add-in would be a second library of the same role.
'@d
'@d CLOSING
'@d   mxMaps>ShutDown, called by ThisWorkbook>Workbook_BeforeClose, closes the libraries (CloseLibraries
'@d   saves only what changed), then releases the model. Closing a workbook fires the application
'@d   events exactly like opening one : events are cut around the closing loop.


'@d#2. Physical structures / 2.10 Installation : the three shipped files
'@d
'@d WHAT SHIPS
'@d   A zip written by BuildAddinUser (xdevBuildAddIn>PackageRelease). It holds INSTALL.txt and one folder,
'@d   MapeXlsm : MapeXlsm.xlam, MapeXlsm_Sources.xlsx (PRODUCT), MapeXlsm_References.xlsx (REFERENCE),
'@d   INSTALL.txt again, LICENSE, NOTICE. Never MapeXlsm_MySources.xlsx, which lives in the user's own
'@d   folder (see 2.09).
'@d   The add-in name is unversioned - a versioned name would add a second add-in at each update instead
'@d   of replacing the first ; the version lives in the MapeXlsmVersion property. The instructions live
'@d   outside the add-in (INSTALL.txt) : a built-in documentation opens only once the add-in is installed.
'@d
'@d WHERE, AND WHY THE UNBLOCKING
'@d   Unblock the zip, copy its MapeXlsm folder into %AppData%\Microsoft\AddIns, browse to the add-in once.
'@d   The folder ships ready-made : a typed name may be mistyped, "Extract All" proposes one named after
'@d   the zip - versioned -, and either would leave two installations after an update.
'@d   %AppData%\Microsoft\AddIns is not a trusted location for Excel (PowerPoint only) ; the
'@d   Explorer's extraction copies the Mark of the Web onto every file ; a marked .xlam is refused
'@d   ("Microsoft has blocked macros..."), and a signature does not lift that for an Excel add-in
'@d   (MS16-088). Only the .xlam needs unblocking : marked libraries are still read and opened.
'@d
'@d ONE RELEASE, CHECKED AT EVERY START
'@d   The build stamps the version into MxLibTech row 4 of both libraries, and their SHA-256 into the
'@d   add-in (MapeXlsmSourcesSha256, MapeXlsmReferencesSha256). mxMapsInstallation - the installation
'@d   seam, a passive service of mxMaps - reads nothing itself : it runs a discovery and judges its
'@d   findings (see 2.09). CheckAtStartup is silent when all is sound, one message otherwise : several
'@d   copies, not found (folders listed), present but not recognized, replaced by a file of another
'@d   role, another release (User build only) - ending on the single remedy, extract the whole zip
'@d   again. In the dev build, a library found outside the libraries\ folder of the repository is a
'@d   problem too, and the remedy names that folder (mxMapsLibraries>DevLibrariesFolder), or the folder
'@d   where no single repository was found. It warns and never blocks : the add-in must open for the
'@d   user to repair it.
'@d   VerifyInstallation (ribbon) also hashes both files, in pure VBA - slow on 20 MB, hence on demand.
'@d   The hashes hold only while nothing rewrites the shipped files : they open read-only in the User
'@d   build, a user showing one is warned, and it closes without saving (see 2.09).
'@d
'@d ONE MAPEXLSM PER EXCEL, AND THE BUILD VARIANT
'@d   The first opened wins : ThisWorkbook>OtherRunningInstance looks at Application.AddIns2 (which also
'@d   lists the add-ins opened by hand), resolves each by Workbooks(name) and recognizes a MapeXlsm by its
'@d   MapeXlsmVersion stamp ; a second one closes itself inside its own Workbook_Open.
'@d   Nothing is stored : a process environment variable would be Win32 only, so no guard on Mac.
'@d   The build variant is stamped (MapeXlsmBuild = DEV / USER), read by ThisWorkbook.IsDevBuild ;
'@d   IsSavable derives from it - never a probe such as Application.Run of an xdev* function under
'@d   Resume Next, whose failure a one-line If reads as success.


'@d#2. Physical structures / 2.11 File I/O surface (fmodFilesFunctions)
'@d
'@d   The delivered add-in's disk surface has two families - zero FSO, zero ADODB, zero file Declare
'@d   outside xdev* :
'@d   Import (the SVG chain) : two Application>GetOpenFilename (mxMapsSvgImport>ImportSvgInteractive)
'@d     and two Open ... For Binary Access Read (fmodFilesFunctions).
'@d   Libraries (see 2.09) : Dir$ over the registered folders (mxMapsLibraries>Discover - Dir$ is not
'@d     reentrant, so names are collected before being probed), Application>ExecuteExcel4Macro to read a
'@d     closed library (mxMapsLibrary>ReadCell / ReadRange), and Workbooks.Open when a library must
'@d     really open (hidden, events off) or when the Excel 4.0 call itself is refused (ReadRange's fallback).
'@d   fmodFilesFunctions hosts the generalist readers :
'@d     ReadWholeFile   - the whole file in one read (appending line by line costs the square of the
'@d                       size, and an SVG may weigh tens of MB) ;
'@d     ReadFileBytes   - the whole file as bytes, opened shared (a library Excel holds open stays
'@d                       readable) ; used by mxMapsInstallation to hash the shipped libraries ;
'@d     ReadFileUtf8    - UTF-8 decode through ReadFileBytes ; silent on a missing file (see 2.04 : Dir$ guard) ;
'@d     GetTempDir      - Windows : expands the 8.3 form (Environ "TEMP" yields BENOT~1 when the user
'@d                       name is non-ASCII, which breaks any quoted command line) ; Mac : TMPDIR in the
'@d                       sandbox container, fails loud when empty (/tmp is not a writable fallback).
'@d   ReadLabelsCsvUtf8 stays in mxMapsSvgImport : it parses a mapshaper format, not a file.
'@d   False friend : NormalizePath normalizes SVG path data (the "d" attribute), not file paths.
'@d   Twin rule : xdevBuildAddIn must stay self-contained (it imports addin\vba\ itself), so TempDirLong is a
'@d   deliberate twin of GetTempDir, error number hard-coded - keep the two in sync, never factor them.


'----------------------------------------------------------
'
' Design - 3. Dynamics
'
'----------------------------------------------------------

'@d#3. Dynamics / 3.01 Event-catching modalities (native vs custom)
'@d
'@d  Excel/MSForms provide events for some objects but not all of them. The add-in mixes ~native~ event sinks
'@d  (WithEvents) with ~custom~ synthesised events (polling loops that diff snapshots) - one strategy per domain :
'@d
'@d  RULE OF THUMB
'@d  -------------
'@d    Native where Excel/MSForms give an event ; a polling watcher (CommandBars OnUpdate for shapes,
'@d    DoEvents for control focus) where it does not. Every custom watcher is suspendable / stoppable
'@d    so programmatic changes don't echo back as fake user events.
'@d
'@d  APP (native)
'@d  -------------
'@d    mxAppEventsManager : Private WithEvents coAppEvent As Application - the single Application-events
'@d    sink. Routes WorkbookActivate / BeforeClose / BeforePrint / NewSheet and SheetActivate /
'@d    Deactivate / BeforeDelete to the map model.
'@d
'@d  SHAPES (custom)
'@d  -------------
'@d    Excel raises no event for worksheet shapes. mxMapShapesEventsWatch hooks CommandBars>OnUpdate
'@d    (WithEvents coCmdBrs) and diffs snapshots to synthesize Created / Deleted / Renamed / Selected /
'@d    Moved / ZOrder / Visibility. mxMapShapes consumes them (WithEvents cpMpShpsEventsWatch).
'@d    Suspendable for programmatic ops (see 3.02).
'@d
'@d  CHARTS (both)
'@d  -------------
'@d    NATIVE : mxDataChart : Private WithEvents cpChart As Chart - real chart events used for
'@d             Chart_Resize (rescale plot area) and Chart_MouseMove (hover tooltip).
'@d    CUSTOM : in-chart edits (bubble scale / gap width / gap depth / overlap) have no native event ;
'@d             the shape watcher detects them via the CommandBars poll and raises
'@d             ShapeItemOnAction(peFCT_SHPEVT_MODFITMS) (RaiseChartEvents).
'@d
'@d  FORMS & CONTROLS (both)
'@d  -------------
'@d    NATIVE : mxUfCtrlEventsDispatcher : one Private WithEvents sink per MSForms control type
'@d             (ChkBox / CLstBx / CmbBox / CmdBtn / CMltpg / COptBt / CSclBr / CSpBtn / CTgBtn / CTxBox),
'@d             each forwarding to the form's handler.
'@d    CUSTOM : "active control changed" has no cheap native event ; mxUfActiveControlWatcher polls
'@d             ActiveControl in a DoEvents loop and raises OnEnter / OnExit, bridged to the handler
'@d             (see 3.03 and 3.04).


'@d#3. Dynamics / 3.02 Events model (watcher + guard)
'@d
'@d WHY A WATCHER
'@d   Excel raises no native events for worksheet shapes (create / delete / rename / move / z-order /
'@d   visibility). mxMapShapesEventsWatch synthesizes them : it hooks the CommandBars>OnUpdate event
'@d   (WithEvents coCmdBrs) and, on each tick, diffs the current selection and shape snapshots against
'@d   cached ones (cdctShapesBySheet / cdctGroupedItemsBySheet / cdctShapesVisibility /
'@d   cdctGroupsBySheet + coOldSelection / csOldSelectionName / csOldSelectionGeometry).
'@d   One subscriber to CommandBars>OnUpdate for the whole add-in : the
'@d   event is among Excel's chattiest, and a second WithEvents would double the cost for two sources
'@d   of truth. What needs the signal gets it notified (e.g. mxMaps>NoteSelectionPaneState, see 3.09).
'@d   WINDOWS-ONLY : CommandBars>OnUpdate does not fire on Mac (and CommandBars exposes no events
'@d   there) -> the whole shape-event pillar is #If Mac-guarded off. See 4.07.
'@d
'@d EVENTS RAISED
'@d   Selected / Deselected / Created / Duplicated / Deleted / Renamed / ZOrderPositionChanged /
'@d   VisibilityChanged / ShapeOnAction / PageSetupChanged, plus ShapeItemOnAction(eItem, old, new)
'@d   for in-chart edits, eItem = peFCT_SHPEVT_MODFITMS :
'@d     NONE / BBLSCALE (bubble scale) / GAPWIDTH / GAPDEPTH / OVERLAP.
'@d   coCmdBrs_OnUpdate is the single dispatcher -> RaiseShapeEvents / RaiseGroupSelectionEvents /
'@d   RaiseMultipleSelectionEvents / RaiseChartEvents.
'@d   mxMapShapes consumes them : its Deleted handler cancels the deletion of a map object.
'@d
'@d LIFECYCLE
'@d   StartWatching(sheet) : hooks CommandBars, snapshots the sheet's shapes - and resets the suspend
'@d                          counter to zero.
'@d   StopWatching         : unhooks, empties the caches.
'@d   The caches are resynced at the seams : group / ungroup, and StopWatching -> StartWatching after
'@d   a data-shapes modification (see 'workflow' 6.3).
'@d
'@d *** THE SUSPEND GUARD ***
'@d   Any programmatic shape manipulation must be wrapped in SuspendWatching ... ResumeWatching,
'@d   otherwise the diff mistakes our own edits for user actions and fires spurious events - the deletion
'@d   of a legend being redrawn would be cancelled, which fires new events, in a loop (see 1.08).
'@d   The guard is reentrant : SuspendWatching increments clSuspendCount, ResumeWatching decrements it
'@d   and only refreshes geometry when it returns to 0 (nested suspends are safe).
'@d   Because StartWatching resets that counter, the user suspension (ribbon button) travels on a
'@d   separate channel, UserWatchSuspended, read by the tick guard - otherwise every Stop / Start
'@d   would silently lose it.
'@d
'@d NOTES
'@d   - Selection identity is read defensively via GetName(Selection) : some selections (e.g. a chart
'@d     Axis) have no .Name, so reading .Name directly would crash coCmdBrs_OnUpdate.
'@d   - Win32-bound : user32 GetCursorPos filters the ticks on the cursor position -> a pillar of the
'@d     macOS-port work (see 4.07).
'@d
'@d THE VISIBILITY CACHE
'@d   mxMapShape>Visible is a cache, kept for performance : primed when the shape is added
'@d   (mxDataShapes>AddDataShape reads Shape.Visible once), then mirrored by the watcher's VisibilityChanged
'@d   handler - which does not run while the watcher is suspended, and ResumeWatching resyncs geometry only.
'@d   So every write of Shape.Visible goes through the model (mxDataShape>Visible, mmodCustomRibbon>
'@d   SetMapItemVisible), never on the shape itself. A stale cache is repaired by a reload.
'@d   A refusal posed in a watcher handler does not hold for code that suspends the watcher : its twin goes
'@d   where that code acts (the credits box, 1.09).


'@d#3. Dynamics / 3.03 UserForm events bridge / dispatcher / interface
'@d
'@d STANDARD DISPATCH FLOW
'@d   An MSForms control's events are sunk by mxUfCtrlEventsDispatcher (WithEvents, one sink per
'@d   control type : checkbox / listbox / combobox / commandbutton / multipage / optionbutton /
'@d   scrollbar / spinbutton / togglebutton / textbox - the textbox also sinks KeyDown) and forwarded
'@d   to the active mxUForm's handler, which implements mxUfCtrlEventsHandlerI.
'@d   mxUfCtrlEventsHandlerI is the contract : a single dispatch entry (HandleControlEvent) where the
'@d   implementing handler maps the event to its own action. One handler per userform :
'@d   mxUfCtrlEventsHDataChoice / HFormatting2 / HGrpsModification / HReloadShpAttribs /
'@d   HShapesVisibility.
'@d   The dispatch is not filtered by EventsEnabled : only the handlers that test themselves exit
'@d   early, and the Activate flow depends on it (the restored MultiPage Change does the loading).
'@d   Reloads use a separate channel, mxUForm.SuppressControlEvents, tested at the top of
'@d   HandleControlEvent and sparing CMltpg_Change, the carrier.
'@d   A handler routes by control function (the Route* procedures of the handler) : a control whose
'@d   Case is missing does nothing, silently. Before stating that a control is not wired, go from the
'@d   control to its function, then grep.
'@d
'@d THE BRIDGE - two cases the standard flow can't carry (mxUfCtrlEventsBridge, one per mxUForm)
'@d   (1) Pseudo-events OnEnter / OnExit : MSForms has no cheap "active control changed" event, so
'@d       mxUfActiveControlWatcher polls the ActiveControl in a DoEvents loop and raises OnEnter /
'@d       OnExit as focus moves (an OnExit may Cancel -> re-SetFocus). The bridge centralises the
'@d       WithEvents capture of those and dispatches to the form's handler.
'@d   (2) Shared ListBox Excel events (AllLstBxes_BeforeDragOver / _MouseMove / _BeforeDropOrPaste) :
'@d       drag-drop logic common to several forms -> owned once by the bridge, called by each handler.
'@d
'@d LIFECYCLE (driven by the userform ; one bridge per mxUForm)
'@d   RunControlEventsWatcher(uf)  from UserForm_Layout    -> starts the watcher (blocking loop)
'@d   EndControlEventsWatcher      from UserForm_Terminate -> stops it
'@d   The DoEvents watch loop runs until Terminate : see 3.04 - nothing placed after
'@d   RunControlEventsWatcher in UserForm_Layout runs until the form closes.
'@d
'@d CLASSIFIED ATTACHMENTS (no parenthood ; see 1.01)
'@d   mxUfCtrlEventsHandlerI   [interface]  - the per-form handler contract.
'@d   mxUfCtrlEventsDispatcher [created locally, not owned] - a local WithEvents sink, not held as a
'@d                            member of mxUForm.


'@d#3. Dynamics / 3.04 The control-watch loop (a UserForm's own message pump)
'@d
'@d  WHY A LOOP - why a form runs a loop
'@d    MSForms gives no "active control changed" event, yet the forms need OnEnter / OnExit as focus
'@d    moves between controls (that dispatch : see 3.03). The trick : rather than
'@d    rely on Excel's modal message loop, the form runs its own loop that polls the ActiveControl.
'@d    Consequence - this loop is the form's runtime : it starts when the form opens and ends only when
'@d    the form closes ; everything the user does with the form happens inside it.
'@d
'@d  THE LOOP  (mxUfActiveControlWatcher>StartControlEventsWatching)
'@d    Do While cbFormUnloaded = False
'@d        ... compare ActiveControl to the last one ; raise OnExit(prev, cbCancel) / OnEnter(new)
'@d            (an OnExit may Cancel -> re-SetFocus the control being left)
'@d        DoEvents          ' hands control back to Excel so the form stays responsive
'@d        Sleep clWATCHLOOPPAUSE
'@d    Loop
'@d    DoEvents is the key : it lets the form process its own clicks / typing while the loop spins.
'@d    StopControlEventsWatching (from UserForm_Terminate) sets cbFormUnloaded = True -> the loop exits.
'@d
'@d  THE INVARIANT - start the loop last in UserForm_Layout
'@d    The loop is entered from UserForm_Layout (via mxUfCtrlEventsBridge.RunControlEventsWatcher), and
'@d    that call does not return until the form closes. Any statement placed after it in
'@d    UserForm_Layout would not run until the form is unloaded.
'@d    RULE : do all form setup first ; starting the watcher must be the last thing UserForm_Layout does.
'@d
'@d  LIFECYCLE
'@d    UserForm_Layout    -> RunControlEventsWatcher   (enter the loop)
'@d    UserForm_Terminate -> EndControlEventsWatcher   (flag it -> the loop exits)
'@d
'@d  WIN32 / MAC
'@d    The loop paces itself with Sleep (kernel32), #If Mac-guarded off -> on Mac it runs DoEvents-only
'@d    (slightly higher CPU while a watched form is open, cosmetic). This pillar is not Windows-only,
'@d    unlike the shape watcher. See "macOS port".


'@d#3. Dynamics / 3.05 Forms and flows
'@d
'@d   Which form shows when, who closes it, and what may show while a form is displayed.
'@d
'@d A FLOW IS DRIVEN BY ITS ORCHESTRATOR, NOT BY ITS FORMS
'@d   A flow that runs through several forms is driven by one procedure : each form collects its step,
'@d   and the orchestrator shows the next one - mxMaps>ProcessNewMap, >ProcessMapSources,
'@d   mxMapsGroupsListSheet>ProcessGroupsLists, >PickGroupsTaxonomyNode,
'@d   mxMapsSvgImport>ImportSvgInteractive. A form never shows the next step of its flow ; it may show a
'@d   dialog of its own and wait on it, as a sub-step (ufSvgImportWizard > ufSourceGeoreferencing,
'@d   ufFormatting2 > ufShapesVisibility).
'@d   Two kinds of forms :
'@d   |--> step forms, modal : the orchestrator waits on Show. They end one of two ways :
'@d   |    - the form hides, and its caller reads the choice and unloads it (ufMapeXlsmObjects,
'@d   |      ufTaxonomyNodePicker, ufSvgImportWizard, ufSourceGeoreferencing). ufMapeXlsmObjects is a
'@d   |      pure selector : ChosenAction / ChosenKey, its close box hiding it with no action ;
'@d   |    - the form acts itself : its button unloads it and the work lives in QueryClose (ufMapsInfos,
'@d   |      ufMapChoice, ufAddNewMapSource, ufAddNewGroupsMatrix, ufSourceCodeSpaces) ;
'@d   `--> work forms, modeless : opened from the ribbon or at the end of a flow, they stay open beside
'@d        the map (ufDataChoice, ufFormatting2, ufGroupsModification, ufImportFormatting,
'@d        ufReloadShapesAttributes), like the documentation forms and the operation markers
'@d        (ufWaitMessage, ufProgressBar).
'@d   The help button of a step form shows ufUserDocumentation modally, on the chapter of that form
'@d   (ufUserDocumentation>ShowChapter ; the form holds the NodeID of its chapter in csHELP_CHAPTER).
'@d   The orchestrator tells the forms which flow they serve through mxMaps>MapSourcePendingAction
'@d   (peFCT_MAPSHT_ACTTYPES) : NONE / SOURCESAUTHORING / GROUPSLISTSAUTHORING / ADDMAPSOURCE / ADDMAP /
'@d   ADDGROUPSLIST / ACTIVATEMAPSOURCE / MODIFYMAPSOURCE / MODIFYGROUPSLIST / EDITTRANSMATRIX /
'@d   ADDTRANSMATRIX - one form, such as ufMapsInfos, serving several flows. The orchestrator sets it
'@d   before the first form and puts it back to NONE when the flow ends. The library commands are ribbon
'@d   callbacks, with no pending action.
'@d
'@d MODAL AND MODELESS
'@d   A modeless form cannot show while a modal one is displayed (#401) ; modal on modal is allowed. The
'@d   step forms being modal, a long work started from inside them cannot show ufProgressBar or
'@d   ufWaitMessage. Rule : a bar belongs to a deliberate foreground work - ProcessNewMap builds the
'@d   catalogue index before loading any form (see 1.026) ; a lazy fill-in stays silent.
'@d   UserForm_Activate is deferred behind the running macro : DoEvents after Show before piloting a
'@d   form.
'@d
'@d THE OPERATION MARKERS  (ufWaitMessage, ufProgressBar)
'@d   ufWaitMessage (one message, no bar, driven by mxMaps>ShowOperationMessage / CloseOperationMessage)
'@d   is for operations with nothing to count (ScaleMap, GetNewMapGroupedIDs) : a bar stuck at 0
'@d   informs less than a sentence. It repaints with Repaint, never DoEvents (which would hand the
'@d   workbook back to the user mid-operation), and its close box is inert. The two markers are never
'@d   shown together : both set and clear the same OperationSheet (see 3.10, LONG OPERATIONS).


'@d#3. Dynamics / 3.06 MSForms traps
'@d
'@d   MSForms has rules no compiler checks : the code compiles, and does something else than it reads.
'@d
'@d EVENTS FIRED BY CODE
'@d   > Setting .ListIndex by code fires Change : a preselection overwrites what the previous wizard step
'@d     posed. Forms carry a "changed from code" flag framing the resolution block, never the whole
'@d     procedure, which also initializes trees and combos.
'@d   > Writing the properties of the page being shown, during its own Change, leaves it unpainted
'@d     (Repaint does nothing) : deferred page reloads are paid on MouseDown, which fires before Change
'@d     (the lazy pages of ufFormatting2).
'@d   > The TripleState CheckBox lies twice : its native cycle is empty -> Null -> checked, and Click does
'@d     not fire on the transition to Null. Never use the control's Value as the state : wire Change,
'@d     advance our cycle from the model state, and force the box to render it (gpcTreeNodeUI>moChk_Change,
'@d     SyncCheck).
'@d
'@d CONTROLS AND PAGES
'@d   > A multipage Page is not a Control : passed through a variable or a parameter typed MSForms.Control,
'@d     its Visible and Enabled (early-bound members of the Control interface) read and write something
'@d     else, without error - Name, Parent and Controls staying right, which misleads the probe. Whatever
'@d     receives a page is declared As Object (mxUForm>UpdateControlsTable, >SaveControlProperties,
'@d     >ReloadPageControlsProperties, >ReloadControlProperties).
'@d   > OptionButtons are grouped per container, and a button dragged over a Frame is not inside it :
'@d     explicit GroupName per column.
'@d   > Font.Bold = False does not take on a label created at run time : it reads back True and draws
'@d     bold ; Font.Weight = 400 does. Boldness is written as a weight (400 / 700).
'@d   > A Frame's ControlTipText shows only over the frame itself, never over the controls inside it : a
'@d     frame hosting run-time controls carries its tooltip on its title label too.
'@d   > Controls.Remove cannot remove a design-time control (#444) : a frame that receives run-time
'@d     controls is empty at design time.
'@d   > A Friend member does not exist on IDispatch : an object read back from a Collection (a
'@d     gpcTreeNodeUI, for instance) goes through a typed variable before a Friend call.
'@d
'@d VOLUME
'@d   UBound(oCtrl.List, 1) marshals the whole list through COM : use ListCount. Never AddItem or
'@d   .List(i, c) per row at volume : a 2D array and .List = av in one go, sized to 10 columns (the
'@d   AddItem store that the drag-drop code reuses), not to ColumnCount.
'@d   A mass rename of controls shifts the substitutions of symmetric If / Else blocks : reread every
'@d   leg after a rename, since they all compile.


'@d#3. Dynamics / 3.07 The virtual tree (gpcTreeView)
'@d
'@d   gpcTreeView > gpcTreeNode / gpcTreeNodeUI : the add-in's tree and list control, drawn with MSForms
'@d   labels and checkboxes inside a host Frame (see 1.01, GENERIC COMPONENTS).
'@d
'@d RENDERING IS BOUNDED BY THE VIEWPORT, NOT BY FOLDING
'@d   The shown rows are flattened in parallel arrays (no COM), ScrollHeight is sized on the whole, and
'@d   only the slice crossing the viewport gets controls for performance reasons.
'@d   MSForms fires Scroll before applying the scroll : the engaged position is ScrollTop + ActualDy. The
'@d   mouse wheel does not scroll a Frame and fires no Scroll.
'@d
'@d A POOL OF CONTROLS, NEVER DESTROYED IN USE
'@d   The controls are a pool created once and rebound at every render : MSForms refuses that the control
'@d   dispatching its event be destroyed or even hidden, so nothing is destroyed while the tree is in
'@d   use, and every property write is conditioned on a real change - boldness included, written as a
'@d   weight (see 3.06). For the same reason, never rebuild a tree from its own event : the rebuild
'@d   destroys the row whose click is still on the stack. The host Frame is empty at design time (#444,
'@d   see 3.06).
'@d
'@d NODES AND THEIR EVENTS
'@d   AddChild stamps the node with DefaultExpanded as it is at that moment : root first, then the
'@d   threshold, then the children.
'@d   NodeCheckChanged fires on a user click only (NotifyCheckChanged is Friend, called from the row UI) :
'@d   re-ticking by code after a rebuild triggers nothing, no guard flag is needed. Symmetrically, a
'@d   rewritten node Caption does not repaint : call Refresh.
'@d   A node's checkbox is a render of the node's state, never the state itself (TripleState, see 3.06).


'@d#3. Dynamics / 3.08 Form state (mxUForm, ufFormatting2)
'@d
'@d   A work form keeps its state from one opening to the next : mxUForm holds it in a controls table,
'@d   saved in the map's backup. ufFormatting2, the largest form, is where the rules below were set.
'@d
'@d THE STATE LIVES IN THE FORM'S TABLE, NEVER ON THE MAP
'@d   The pages' Enabled and the selected page are written on the click (mxUForm>UpdateControlsTable) and
'@d   read back from the table. Nothing is recomputed from the map at load ; only a model setting may be
'@d   read when the information is another level's. A page is never read through a variable typed as a
'@d   Control (see 3.06) : its state would be read, then saved, wrongly.
'@d
'@d THE OBJECTS MULTIPAGE
'@d   It opens on its saved page, else Charts, else its first enabled page
'@d   (mxUForm>SetObjectsMultipageStartPage), chosen before the template page is hidden. It is built in
'@d   two places (AllLvls_Change at the first load, mxUForm>ReloadPageControlsProperties at the reload) :
'@d   any building behaviour goes in both. LoadedPages may lie : the reload lists the pages before they
'@d   open.
'@d   What is set on a chart's page is copied onto its data pages (MirrorChartPage, CopyChartPageControls,
'@d   a list of 19 control prefixes, MirroredControlPrefixes) - values only, one way ; a page never opened
'@d   takes, at its opening, the chart page's values for what it never saved.
'@d
'@d ROUTING
'@d   EventsEnabled does not block the routing of the controls : SuppressControlEvents does (see 3.03).
'@d   A nested event rewrites ctCtlPrpts : after a routing, read oCtrl.Name.
'@d
'@d CAPTIONS AND COLOR BUTTONS
'@d   mxMapsLocalizer>LocalizeControls keys an OptionButton by its type and function (COptBt_LblPos1),
'@d   the same for the three chart types ; a caption that depends on the chart type is set afterwards -
'@d   InitDShapeLabelPositionOptBtns, called by Actions_Change on the data pages and on the chart page
'@d   (container token), with the enabled state each type allows (see 1.05).
'@d   Color buttons open Excel's dialog (see 'workflow' 6.61) and, when something is chosen, tick the
'@d   matching visibility box (TickVisibleBox) ; the title's format frames are greyed while no title
'@d   shows (designer).


'@d#3. Dynamics / 3.09 Selection pane memory
'@d
'@d   The selection pane is a property of the application, not of a workbook nor of a sheet : "one state
'@d   per tab" is a fiction kept alive by events. Its command bar name depends on the Excel version
'@d   ("Selection" from 2016, "Selection and Visibility" before) : always go through
'@d   mxMaps>SelectionPaneCommandBar, never a literal.
'@d
'@d A TWO-STAGE STORE
'@d   VOLATILE  : a session dictionary keyed "<workbook>|<codename>" (SelectionPaneKey), one state per
'@d               tab, any sheet ;
'@d   PERSISTED : for map sheets, the map backup (SaveFlagsSelectionPaneState /
'@d               LoadFlagsSelectionPaneState) - the leg that survives closing, so a map reopens in the
'@d               state it was closed in.
'@d   RememberAndHideSelectionPane(leaving sheet) records both stages, then closes the pane ;
'@d   RestoreSelectionPane(entered sheet) applies the volatile state, falling back on the backup for a
'@d   map ; NoteSelectionPaneState records a state the user made.
'@d   mxMaps>SetActiveMap restores the pane after LoadMap. The new-sheet event remembers and hides it on
'@d   the previous sheet itself, and raises mxAppEventsManager.SheetBeingAdded : the SheetDeactivate that
'@d   follows the insertion then leaves the pane alone and lowers the flag. A WorkbookDeactivate is
'@d   needed besides SheetDeactivate, and the state is
'@d   remembered at the top of WorkbookBeforeClose, before the save.
'@d
'@d OUR OWN MOVES
'@d   SuspendSelectionPaneTracking / ResumeSelectionPaneTracking bracket the add-in's own pane moves : a
'@d   counter, not a flag, so nested suspensions do not un-suspend early (same pattern as the shape
'@d   watcher's clSuspendCount). NoteSelectionPaneState ignores what happens under suspension.
'@d   The signal comes from the single CommandBars.OnUpdate subscriber (the shape watcher, 3.02), which
'@d   notifies mxMaps : NoteSelectionPaneState is idempotent, its caller firing on any bar that moves.
'@d   A deleted sheet or a pane the host refuses never breaks a deactivation : those errors end the
'@d   procedure quietly, after resuming the tracking.
'@d
'@d THE RIBBON BUTTON  (tgSelectionPane)
'@d   The add-in's own toggle, with the native picture : its label follows the interface language, where
'@d   the native button followed Office's. mmodCustomRibbon>RCbSelectionPaneOnAction writes
'@d   SelectionPaneCommandBar.Visible ; >RCbSelectionPaneGetPressed reads >IsSelectionPaneVisible.
'@d   NoteSelectionPaneState and RestoreSelectionPane invalidate it
'@d   (mmodCustomRibbon>InvalidateSelectionPaneControl), so it follows a pane moved by the user or by a
'@d   sheet switch.


'@d#3. Dynamics / 3.10 Sheet switches : by the program or by the user
'@d
'@d THE RULE
'@d   Leaving the sheet or the workbook with a window open would cut that window off mid-work : the user
'@d   is warned, then the windows are unloaded, or the user stays. A switch the program makes in its
'@d   normal course triggers nothing. The documentation forms are left alone : they are made to stay open
'@d   beside the work.
'@d
'@d LONG OPERATIONS  (mxMaps>OperationSheet)
'@d   OperationSheet names the sheet a running long operation belongs to ; the wait window and the
'@d   progress bar set and clear it (see 3.05). If the user leaves that sheet meanwhile,
'@d   GuardOperationInProgress offers to interrupt the operation (OperationCancelRequested) or sends
'@d   the user back to its sheet. Excel defers a workbook activation until the macro ends, so only the
'@d   sheet-tab path really intercepts.
'@d
'@d THE GUARD  (mxMaps>GuardSheetSwitch, from coAppEvent_SheetActivate and coAppEvent_WorkbookActivate)
'@d   The sheet left is noted at deactivation (mxMaps>SheetSwitchOrigin) ; the decision is taken at
'@d   ACTIVATION - neither event carries a Cancel. In this order :
'@d   1. a hold is alive (IsSheetSwitchByCodeHoldActive) : the program's own switch, it goes on ;
'@d   2. a long operation runs : GuardOperationInProgress - cancel it, or be sent back to its sheet ;
'@d   3. concerned windows are visible (UFormSwitchPolicy : every form but the documentation ones and the
'@d      operation markers ufProgressBar / ufWaitMessage) : CloseUFormsBeforeLeaving asks ; Yes unloads
'@d      them, No sends the user back to the sheet they left, under a hold ;
'@d   4. nothing open : it goes on.
'@d   The same CloseUFormsBeforeLeaving runs before a command that leaves the sheet by code
'@d   (ProcessMapSources, ProcessGroupsLists, RCbAddLibraryFolder) : the user is asked when it is time.
'@d
'@d THE HOLD  (mxMapsSheetSwitchByCodeHold, RAII)
'@d   Every switch made by code runs under a hold : Set h = ThisWorkbook.Maps.BeginSheetSwitchByCodeHold,
'@d   in a local variable ; Class_Terminate lowers the count (EndSheetSwitchByCodeHold raises when it would
'@d   go below zero). Holders : mxMapsSheets>CopySheetTo, >DeleteSheet, >SetNewSheet ;
'@d   mxMapsLibraries>CopySheetToActiveWorkbook, >CreateLibrary, >ShowLibraryForEditing ;
'@d   mxMapsLibrary>CloseLibrary, >Visible ; mxMapsGroupsListSheet>StartGroupsListModification ; the
'@d   translation authoring ; mxMapDataSheet>AddNewDataSheet ;
'@d   mxMapsLocalizer>ShowLocalizedStringsForEditing ; and the guard's own return.
'@d   Two invariants :
'@d   > the events of a switch by code fire synchronously, inside the statement that causes it : the hold
'@d     covers them ;
'@d   > a hold never spans the user's hand - no DoEvents, no modeless form, no Application.InputBox, no
'@d     progress-bar repaint under it ; a MsgBox is harmless. Otherwise a switch the user makes meanwhile
'@d     passes for the program's.
'@d   A workbook switch made by hand raises the workbook events only, never SheetActivate :
'@d   coAppEvent_WorkbookActivate therefore refreshes the ribbon in every case.


'@d#3. Dynamics / 3.11 The map-drawing window : state and invariants
'@d
'@d   From the template copy to the data choice, a new map is built across several forms ('workflow' 6.1
'@d   and 6.2). During that window the map exists only in part : the rules below keep everything else
'@d   from touching it.
'@d
'@d THE WINDOW FLAG  (mxMaps.MapDrawingInProgress)
'@d   True from mxMaps>AddNewMapSheet to the end of ProcessNewMap, whether the wizard completes, is
'@d   cancelled or fails. It means "a map-drawing window owns the map" : whatever would load, activate
'@d   or watch a map asks it first.
'@d
'@d NO ACTIVE MAP DURING THE WINDOW
'@d   The previous map is closed cleanly before the window opens (LeaveActiveMap : attributes saved,
'@d   watch stopped), and ActiveMap stays Nothing until the new map is drawn. Every transverse reader -
'@d   shape and application events, ribbon callbacks - then sees one coherent state, "no active map",
'@d   instead of a half-built one.
'@d
'@d THE EMBRYO, AND THE GUARD THAT PROTECTS IT
'@d   The map under construction is an embryo : a template copy with no backup yet. LoadMap refuses a
'@d   map sheet without a backup, and any reload would wipe the embryo. So the events manager never
'@d   (re)activates a map while the window is open : If .MapDrawingInProgress = False Then .SetActiveMap
'@d   (mxAppEventsManager>coAppEvent_SheetActivate and its twin coAppEvent_WorkbookActivate). Without
'@d   it, coming back to the sheet mid-wizard (Alt-Tab) would fire SheetActivate and reload the map.
'@d
'@d THE WIZARD CARRIES THE CHOICE, THE MAP CARRIES ITS OWN WRAPPER
'@d   DrawMap handles two mxMapSourceSheet : the wizard's SourceSheetForNewMap carries the user's
'@d   decisions (AreGroupsStatic, GroupID, groups list, selection, neighbours) ; the map's own
'@d   MapSourceSheet is re-initialized from the sheet (identity, settings, sectors) and receives neither
'@d   the GroupID nor the list codename (the map keeps it on GrpsLstSheetCodeName). A function that reads
'@d   the choice from ambient state works in the wizard and breaks at drawing : a service called on both
'@d   sides takes its inputs as arguments.
'@d
'@d CANCEL AND ROLLBACK
'@d   A cancelled or failed window leaves no half-map behind : MapDrawingInProgress cleared, ActiveMap
'@d   Nothing, the map removed from the collection and its sheet deleted. Removing without nulling
'@d   ActiveMap, or the reverse, would leave a dangling embryo. The sheet deleted is the one AddNewMapSheet
'@d   created and handed to ProcessNewMap, never one resolved through ActiveSheet or the model, which may
'@d   answer a map of the user.
'@d   MapDrawingCanceled says the user cancelled (the close box of ufMapsInfos or ufMapChoice).
'@d   ProcessNewMap reads it to skip what follows ; a late SheetDeactivate of the sheet the user
'@d   started from, fired after the embryo's sheet is deleted, reads it too, does nothing and lowers it.



'----------------------------------------------------------
'
' Design - 4. Transversal
'
'----------------------------------------------------------


'@d#4. Transversal / 4.01 Naming conventions
'@d
'@d GENERAL
'@d   > Classes prefixes : mx* (model), gpc* (general purpose components), mmod* / fmod* (menus/functions modules), uf* (userforms),
'@d     xdev* (dev tooling, excluded from the User build).
'@d   > Properties : no abbreviated property names
'@d     Discriminant enums / properties are named ~Type~ (ShapeType, ObjType, SheetType).
'@d   > Procedures : name a procedure by its gesture, not by its destination
'@d
'@d ENUMS
'@d   Public         pe<DOMAIN>_<GROUP>[_<SUBJECT>]   e.g. peOBJ_MTYPES_SHTTYPES, peIDS_MAPOBJ_SHPTYPES
'@d   Private/class  ce<...>                          e.g. ceRNG_BACKUP_COL, ceRNG_GLISTS_COL
'@d   Members repeat the enum stem : peOBJ_MTYPES_SHTTYPES -> peOBJ_MTYPES_SHTTYPE_MAP
'@d   No public variable : a Public Enum lives in its owning module.
'@d
'@d CONSTANTS  (c<type> & UPPERNAME)
'@d   ci integer / cl long / cs string / csng single / cdbl double - clWATCHLOOPPAUSE, csTEMPLATE_SERIAL,
'@d   cdblFRAMEMARGIN.
'@d   Note : ci in a Const = integer ; ci as a field = instance (the Const keyword disambiguates).
'@d   A Public Const of a class module is not visible from outside : two classes sharing a constant twin it,
'@d   with a note on both sides.
'@d
'@d MEMBER FIELDS  (module-level private)
'@d   mx* classes -> c-prefix
'@d     cp<Prop>   backs a public/private class property, untyped (the one exception) - cpParent, cpMapIDsHandler
'@d     ci<Name>   the class's held instance/backing object - ciMaps, ciMapShape, ciTable
'@d     c<type>    typed working field (co object / cs string / cl long / cb boolean / csng single /
'@d                cdct dictionary - e.g. coCmdBrs, csOldSelectionName, clSuspendCount, cdctShapesBySheet)
'@d   gpc* / modules / forms -> m-prefix
'@d     m<type>    mo object / mc collection / ml long / mb boolean / mdct dictionary
'@d                - moTree, mcNodeUIs, mbNavigating, mdctRefHeaders
'@d
'@d LOCALS / PARAMS  (type-prefixed, no c / m)
'@d   scalars : s string / o object / i integer / l long / b boolean / sng single / v variant / e enum
'@d   arrays  : a<type> - av variant / as string / al long / ai integer / ab boolean
'@d   e.g. sName, oShape, lLineNo, eSheetType, vSerial, avGroups, asKeys
'@d
'@d FUNCTION-NAME FAMILIES  (see 4.02)
'@d   Is* / Has*  boolean tests
'@d   Get*        reads / extracts a value
'@d   Set*        builds & returns a value (not a VBA property Set)
'@d   Make*       assembles a full ID
'@d   Required*   the fail-loud twin of a tolerant resolver (RequiredSheetByCodeName, RequiredSourceSheet)
'@d
'@d ERROR NUMBERS
'@d   The delivered product (mx* / fmod* / mmod*) raises the members of the public enum
'@d   peERR_ERRHDL_CODENBRS (fmodErrorsFunctions) ; gpc* and xdev* use hard-coded unique numbers and no
'@d   shared enum - a shared constant would be a compile dependency for self-contained modules.


'@d#4. Transversal / 4.02 ID parsing and families
'@d
'@d ROLE
'@d   mxMapIDsHandler is the single authority for building, parsing and testing every map ID string -
'@d   shape InstanceUIDs and userform control names alike. One per map (held by mxMap). It caches all
'@d   sub-part lengths from the map's padding width (DefineIDLengths) ; IDsDefaultSeparator is the
'@d   segment separator ('_'), PaddingCharacter the padding character ('$').
'@d
'@d VOCABULARY OF SECTORS' IDS
'@d   Except for SourceId (raw ID), each sector's name says what was put in front :
'@d     SourceID   the raw code of the referential (a data column, a groups-list key) ;
'@d     PaddedID   the sourceID padded to the maximum width of SourceID in a map source ;
'@d     ParentedID the paddedID prefixed by the paddedIDs of its ancestors - ancestors first, its own
'@d                last ; the separator joins the segments and the length gives the level ;
'@d     GroupedID  the parentedID prefixed by the GroupID.
'@d   The paddedID is stored nowhere : it only exists as a segment.
'@d   Besides sectors, synthetic IDs (backgrounds, legends, default and manual groups) have no code in
'@d   any referential (code spaces ; see 1.023) : MakePaddedID builds them from a prefix and a serial,
'@d   exactly as wide as the width it receives.
'@d   Shapes related to a sector (SectorShapes or DataShape) have the same prefix as the SectorShape they
'@d   are related to.
'@d   A source code never contains IDsDefaultSeparator ; "-", "." and "~" are legal and present in the
'@d   delivered data.
'@d
'@d SECTOR'S ID ANATOMY  (shape IDs, left to right)
'@d   [group prefix]_[parentedID]_..._[serial]_[layer ID]_[level ID][suffix]
'@d     the parentedID is filled with separators to the level-4 width, then a 4-character sector serial
'@d     ("____" for the main sector, 0001..9999 otherwise ; see 1.04) ;
'@d     suffix = map-shape-type + map-object-type + token serial (SetSuffix),
'@d              e.g. a sector shape : _sctShp (type) + _S (object) + serial.
'@d     token serial = last 4 chars ; serial number = last 2 chars.
'@d
'@d NATIVE CODES ARE NORMALIZED INSIDE MAPEXLSM - converted at every crossing
'@d   A source carries the native codes of its provider (the SourceID : "01", "AUT"), and so do groups
'@d   lists, data columns and user input. MapeXlsm normalizes them for its own objects : every segment
'@d   padded to the source's width ("01" -> "__01"), then composed into IDs cut by position
'@d   (ParentedID, GroupedID, shape names) - one missing character shifts the code, the level and the
'@d   parent of everything after it.
'@d   A native code and a normalized one are never compared without a conversion :
'@d     into the map  : pad to the width (mxMapSourceSheet>WriteDerivedIDs for the sectors of a source ;
'@d                     mxMapSourceSheet.GroupID's Let for a group from a list - idempotent) ;
'@d     out of it     : strip the padding (GetIDSourceIDFromParentedID / GetIDSourceIDFromGroupedID).
'@d   A forgotten conversion raises nothing where it happens : "01" compared with "__01" is simply
'@d   False, a block does not run, and the error (often a #5) surfaces far from its cause.
'@d   Hence : a top-level sector is found by the absence of a separator in its ParentedID, never by
'@d   comparing a native code with a normalized one ; any match with an external referential compares
'@d   SourceIDs.
'@d
'@d THE PADDING WIDTH IS A PROPERTY OF THE SOURCE, PERSISTED PER MAP
'@d   peIDS_SCTSHP_IDLNGTHS holds two minimums, not one, and the distinction is the point : one
'@d   is about the geometry of the identifier, the other about the length of a source code :
'@d     peIDS_SCTSHP_IDLNGTH_SOURCE_MIN = 1   the length of a source code - one character is legitimate ;
'@d     peIDS_SCTSHP_IDLNGTH_SOURCE_MAX = 12  its upper bound (provider codes run from
'@d                                           1 to 12, see 1.023 ; the dictionary refuses at load a
'@d                                           space allowing longer ones) ;
'@d     peIDS_SCTSHP_IDLNGTH_PADDED_MIN = 2   the width of a PaddedID, that is the geometry.
'@d   Why the geometry floor is 2 and not 1 : at width 1 MakePaddedID computes a serial of
'@d   length zero, and GetIDDefaultGroupID returns "G0", two characters, where GetGroupIDLength
'@d   announces one. Two distinct groups would share an identifier.
'@d   N.B. the floor also lives in SetPaddedIDLength, not only in the control : that procedure derives
'@d        the width from the data, the longest code of column G. A source whose codes are all one
'@d        character would fall there on its own, even with a relaxed control.
'@d   N.B. a padded numeric code is a currency literal to Excel : "$1" written in a cell becomes the
'@d        number 1 in currency format. The parade is NumberFormat = "@" before writing. Only numeric
'@d        codes of mixed lengths meet the trap : a fixed-width space is never padded.
'@d   N.B. the same trap hits the native codes : every identifier column the add-in writes (a data sheet
'@d        key, a groups matrix or list, a translation matrix) is set to NumberFormat "@" first, without
'@d        which "01" becomes 1 and the key stops matching.
'@d   Each source has its own width (mxMapSourceSheet.PaddedIDLength, SetPaddedIDLength) ; each map
'@d   persists its width and owns its handler, so mixed widths in one workbook work, and a shape of
'@d   another width is simply ignored by IsShapeAMapObject. Re-padding a source invalidates the maps drawn
'@d   from it : redraw them.
'@d   PadGroupID leaves a code longer than the width intact (the import guard owns that fault) : a list too
'@d   wide for a source mints groupedIDs that match nothing - hence the width filter (see 1.023) and the
'@d   SELECTIONMATCHESNOSECTOR guard (see 1.11).
'@d   To diagnose a prefix width, read it by Split(id, IDsDefaultSeparator)(0) : GetIDGroupID cuts at the expected width
'@d   and always looks right. The synthetic prefix literals (groups, background, legend) must stay long enough for the widest
'@d   source - at least peIDS_SCTSHP_IDLNGTH_SOURCE_MAX - 2 characters, MakePaddedID keeping the first (pad width
'@d   - 2) ; they are lengthened by suffix, which is backward compatible.
'@d
'@d THE ALPHABET  (the 7 public enums of mxMapIDsHandler)
'@d   peIDS_SCTSHP_IDLNGTHS   ID length bounds : padded min = 2 ; source min = 1 / max = 12
'@d   peIDS_MAPSHP_LEVELIDS   peLevel0..4, peAllLevels, peBackgroundShapesLevel / peGeocodedShapesLevel /
'@d                           peLegendShapesLevel
'@d   peIDS_MAPOBJ_SHPTYPES   mx shape types, 3-char token : bgd sct clr ccl bar pie rdr lne aut gcd lgd grp ;
'@d                           exceptions : series gneric toplvl
'@d   peIDS_MAPOBJ_EXLTYPES   Excel object, 3-char : Shp / Clr / Cht / Lbl / none
'@d   peIDS_MAPOBJ_OBJTYPES   mx object suffix, 1-char : T B S C D O L G A / none (token serial '_AAA')
'@d   peCTL_ALLUFS_CTLTYPES   control types (checkbox, combo, label, ...)
'@d   peCTL_ALLUFS_CTLFCTNS   control functions, each tagged by its owning userform
'@d
'@d FUNCTION FAMILIES  (module sections A-H)
'@d   Is* / Has* : tests - two flavours that must not be confused :
'@d                - positional (structural) : IsShapeAMapObject checks length + separators at level
'@d                  positions -> only a real map ID passes ;
'@d                - loose (segment) : HasIDPrefix / HasIDSuffix accept any name and just test a leading
'@d                  / trailing segment.
'@d   Get*       : extracts a segment (GetIDGroupID, GetLvlFromID, GetDataShapeTypeFromID,
'@d                GetControlFunction, ...). GetControlFunction reads a fixed width (7 characters) : a
'@d                function that serves as a prefix (SetControlFunction(peLblPos) = "LblPos", for
'@d                LblPos1..4) never equals what it reads - compare with Like prefix & "#"
'@d                (IsControlFunction).
'@d   Set*       : builds a segment and returns a string (not a VBA property Set) - SetSuffix,
'@d                SetMapShapeType, SetControlName, SetIDLevelID, ... (there is no MakeSuffix).
'@d   Make*      : assembles a full ID (MakeSectorShapeID, MakeDataShapeID, MakeBgdShapeID, MakePaddedID,
'@d                MakeLegendShapeID, ...).
'@d
'@d *** COHERENCE LANDMINES (mxMapIDsHandler) ***
'@d   - Hard-coded serial codes other code depends on :
'@d         > sector label "00" / "_D00" ;
'@d         > sectors-colors frame "00" / "_C00" ;
'@d         > first data "_D01" (immutable) ;
'@d         > main sector "____".
'@d   - An id that reaches the ribbon XML must be strictly alphanumeric : a "$" (the padding character)
'@d     makes Office reject the whole menu XML, silently. Tags stay intact (they are parsed).


'@d#4. Transversal / 4.03 Internationalization (i18n) - architecture
'@d
'@d TWO LANGUAGES
'@d   Every displayed text follows one of two languages :
'@d     - the map language, for what is drawn on the map and in its legend ;
'@d     - the interface language, for everything else : forms, ribbon, dialogs, MsgBox, progress bar.
'@d   Interface : mxMapsLocalizer.Language. Persisted as the LANGUAGEID user setting
'@d               (peOBJ_MXTPES_LIBSTNG_LANGUAGEID) in the default user library (see 2.09), and written
'@d               only by an explicit pick in the ribbon (RCbMxLanguage) - the setter writes nothing.
'@d   Map       : mxMap.Language. Per drawn map, persisted in the project block of the backup, chosen in
'@d               the wizard then in the "map" dropdown (RCbMapLanguage). It may be the sentinel
'@d               csLANG_SOURCE, "the source's own language" : the source's native words, whatever they are.
'@d   The map dropdown offers what the source offers (mxMapsLocalizer>GetSourceAvailableLanguages) : its
'@d   own language, the columns of its matrix, the columns of the code lists its levels declare. With
'@d   the source's library closed, the map's own language alone.
'@d   At opening (ThisWorkbook>InitMapsLanguage) : the LANGUAGEID setting, read closed
'@d   (mxMapsLibraries>ReadUserSetting never opens nor creates the library) ; else the Office UI
'@d   language (Application.LanguageSettings, under a bounded On Error Resume Next : unavailable on Mac) ;
'@d   else 1033 whenever Localized_Strings holds no column for the language found.
'@d   Language names : mxMapsLocalizer>GetLanguageLabel returns the endonym, on the primary language id
'@d   (LCID And &H3FF) - except Croatian, named on its full LCID 1050, since 0x1A is shared with Serbian
'@d   and Bosnian. An unknown code returns the code itself. A name outside cp1252 is built with ChrW ;
'@d   Greek and Bulgarian are transliterated (dist/scripts/geodata/_common/translit.py).
'@d   dist/scripts/dev/audit_i18n_content.py checks that every language met in the libraries has a name.
'@d
'@d THE STORES
'@d   1. Localized_Strings - in the add-in : the add-in's own texts, one column per interface language
'@d      (the columns are the list of interface languages). Read by
'@d      mxMapsLocalizer>GetText(key, [language]). Asked without a language, it reads the interface
'@d      language ; a language with no column, or no text for the key, falls back on English (1033,
'@d      csLANG_TEXTFALLBACK) : a column being filled never shows an empty text. Edited through
'@d      ShowLocalizedStringsForEditing / FinalizeLocalizedStrings (dev build).
'@d   2. Translation matrices - one sheet per owner, in the owner's library : MapT<serial> for a map
'@d      source, GrpT<serial> for a groups list, named by the owner's TRANSLATIONSHEET setting (a derived
'@d      source carries its own copy). Rows = key | text type | one column per language. Key = the padded
'@d      ParentedID (sector), the GroupID (group), "#<level>" (a level title override), a metadata name ;
'@d      text type = peOBJ_MAPSRC_TXTTYPES. Authored through mxMapsTranslationAuthoring ('workflow' 4.1
'@d      to 4.3) ; never written into the PRODUCT library (IsUserEditable).
'@d   3. Code lists - in the reference library, one sheet per issuer, translations included (see 1.025) :
'@d      the name of an official code in each of the 18 languages. Read by
'@d      mxMapsCodeListsSheet>GetLocalizedCodeLabel(space, code, language).
'@d   4. Maps_SectorsTypes_i18n - in the reference library : the label and the unit label of each
'@d      sectors type, which name the map levels (see 1.024).
'@d   5. Maps_Taxonomy_i18n - in the reference library : the labels of the catalogue tree (see 1.022).
'@d   6. The data sheet - in the user's workbook : headers and values, never translated.
'@d   Stores 2, 4 and 5 share one shape and one reader : mxMapsLocalizer>GetLocalizedMapItemText(owner
'@d   workbook, matrix codename, language, key, text type, fallback). The matrix is looked for in its
'@d   owner's workbook only, a codename being unique within one workbook ; one matrix is cached at a time.
'@d
'@d WHO ANSWERS WHAT
'@d   text                               language    read from, in this order
'@d   sector name, long                  map         source matrix -> code list of the level's space
'@d                                                  (skipped in the source's own language) -> native
'@d   sector name, short                 map         source matrix -> native
'@d   level title                        map         native in the source's own language ; otherwise
'@d                                                  source matrix "#<level>" -> sectors type unit
'@d                                                  label -> native
'@d   group level title                  map         Localized_Strings (PJT_SECTGRPS_OBJ_LBEL_GROUP)
'@d   group label                        map         by its store - see GROUP LABELS
'@d   source name, description, licence  map, else   source matrix (metadata rows) -> native
'@d                                      interface
'@d   catalogue tree                     interface   Maps_Taxonomy_i18n -> native
'@d   the add-in's words on the map      map         Localized_Strings : generic legend titles, legend
'@d                                                  annotations (pivot, mean), the range "to", generic
'@d                                                  group labels, data type names, the credits box
'@d   data headers and values            -           the data sheet, as typed
'@d   forms, ribbon, dialogs, MsgBox     interface   Localized_Strings
'@d   A sector, level or group name shown inside the add-in (a combo, a tree, a formatting page) is
'@d   resolved exactly as on the map, never through Localized_Strings.
'@d   The two inventories are independent : a source may offer a language the add-in cannot write.
'@d   Its own names then follow the map language, while the add-in's words fall back on English, never
'@d   on the interface language. mxMapsTranslationAuthoring>ControlTranslationMatrix warns about it before a
'@d   matrix is imported.
'@d
'@d RESOLVED ONCE, KEPT IN THE MAP
'@d   The model's collections keep the native texts (mxSector : LongLabel / ShortLabel / LevelLabel ;
'@d   mxSectorsGroup : DefaultLongLabel / DefaultShortLabel). Each kind of displayed text has one rule,
'@d   in one place :
'@d     sector name   mxMapSourceSheet>GetSectorLabel
'@d     level title   mxMapSourceSheet>GetLevelTitle
'@d     group label   mxSectorsGroup>ResolveLabel
'@d   At drawing, mxMapLabels>Build runs these rules for every sector, group and level, in every language
'@d   the source offers, and >Save writes the result - the map's label table - into the backup sheet
'@d   (a language is written only where it differs from the native). At reopening, >Load reads it back :
'@d   a drawn map displays, and changes language, with no library.
'@d   The accessors read the table first (mxSector>GetLabel, mxSectorsGroup>GetLabel, mxMap>MapLevels) ;
'@d   a key the table lacks (a sector added after the build) is resolved live, which needs the library.
'@d   To display a label, call the accessor ; never read a native field for display.
'@d   A drawn map is therefore a photograph (see 2.08) : a source corrected afterwards changes nothing on
'@d   it, except at a language change.
'@d
'@d CHANGING THE MAP LANGUAGE  (mxMap>RelabelMap)
'@d   The one moment a drawn map reads its source again, the exception to A DRAWN MAP IS A PHOTOGRAPH
'@d   (2.08). mxMap.Language set ; the source's cached
'@d   attribute arrays invalidated, their label column being localized ; mxMapLabels>Build and >Save
'@d   first, so that nothing reads the former table ; then every shape text displayed again
'@d   (mxMapShapeText>InitTextBuiltInParent, >InitText, >DisplayText), the legends
'@d   (UpdateAllLegendTypes), the series data labels and the credits box ; the autonomous labels refitted
'@d   to their new text. Nothing is stamped on the shapes : the text always comes from the accessors.
'@d   The catalogue index follows the interface language, never the map dropdown (see 1.026).
'@d
'@d GROUP LABELS  (mxSectorsGroup.LabelStore, enum peI18N_TMODES_STORES)
'@d   MAPTRANSMATRIX : the matrix of the groups' owner - the source's for static groups, the groups
'@d                    list's for dynamic ones -> native (DefaultLongLabel / DefaultShortLabel).
'@d   ADDINSTRARRAY  : the default and out-of-group groups -> GetText(LabelI18nKey, map language).
'@d   USERTYPED      : a group the user creates or renames, or whose members change in a form
'@d                    (ufGroupsModification, ufGroupsAssignment) -> its LongLabel, as typed, never
'@d                    translated. An untouched group of ufGroupsAssignment keeps its store, and stays
'@d                    translatable.
'@d   The backup keeps the store in its own column, ceRNG_BACKUP_COL_GROUPS_LABELSTORE (see 2.06).
'@d
'@d PITFALLS
'@d   - One key, two objects : on one source "AUT" is the sector Austria and the GroupID "other
'@d     countries". A key replacement in a matrix filters on the text type ; a GroupID never migrates
'@d     with the sectors.
'@d   - A source's name, description and licence are read in the matrix its TRANSLATIONSHEET setting
'@d     points to (mxMapSourceSheet>Localize) : a wrong pointer shows another map's name, without error,
'@d     with a symptom that imitates a stale cache. Check the pointer before the cache ;
'@d     MapTranslationSheetCodeName ignores a pointer that does not resolve in the source's own library.
'@d   - A new source matrix leaves out the sectors whose code a list holds (see 1.025) : a filled cell
'@d     there would override the official name, the matrix being read first.
'@d
'@d WRITING THE ADD-IN'S TEXTS
'@d   - Which call : a source text -> its resolving accessor ; an add-in word drawn on the map ->
'@d     GetText(key, ParentMap.Language) ; anything off the map -> GetText(key).
'@d   - Form keys are derived : mxMapsLocalizer>LocalizeForm / LocalizeControls build a control's key
'@d     from its name, so a key with no literal in the code is reached by construction - never purge one
'@d     on a grep (dist/scripts/dev/check_i18n_keys.py knows the rule).
'@d   - A message that carries values is one template per case, the values in {1}, {2}... :
'@d     mxMapsLocalizer>GetTextWith(key, values...). Each language keeps its own word order. One pass,
'@d     left to right : a value holding "{2}" is written as is. A placeholder with no value raises.
'@d     Never a key composed at run time : the key audits read the literals.
'@d   - Five forms do not go through LocalizeForm, on purpose - an audit that only asks "who calls
'@d     LocalizeForm" would count them as debt :
'@d     - ufProgressBar, ufWaitMessage : shells that display what the caller hands them (sCaption,
'@d       sMessage, sFormCaption, sMssg) ; localizing is the caller's job, and every caller passes
'@d       GetText. The check worth keeping is "who passes a literal to a shell" ;
'@d     - ufDataChoice, ufMapsInfos : their captions are set by hand, since a key derived from a control
'@d       name cannot express them - one name yields one key. ufDataChoice's captions are positional (two
'@d       frames share one key), composed at run time and state-dependent ; its tooltips, which have none
'@d       of those traits, take the keys LocalizeControls derives. ufMapsInfos sets its eight panel titles
'@d       by hand, and captions its action button by the pending action and, for (de)activation, by the
'@d       state of the selected source ;
'@d     - ufUserDocumentation : it has no fixed text to translate. Its caption is a language-neutral
'@d       literal, and the titles and bodies it shows come from the add-in's UserDoc sheet, one
'@d       Title_<LCID> / Body_<LCID> column pair per language, read in the interface language
'@d       (BuildUserDocTree). A language with no pair reads the 1033 pair, then the first pair : the title
'@d       and the body always come from the same language.
'@d
'@d LETTERS OUTSIDE THE CODE PAGE
'@d   VBA converts two texts to the code page of Windows : a MsgBox, and the title of a form. On a French
'@d   system, a Polish or Czech letter then loses its accent or becomes "?". The captions of the controls
'@d   keep every letter. fmodMessagesFunctions answers both cases :
'@d     - its MsgBox hides VBA's : a project's own public procedure comes before the libraries, so a plain
'@d       MsgBox lands there. It calls MessageBoxW, task modal and without an owner, so that no Excel
'@d       window nor modeless form answers a click while the message waits ;
'@d     - SetFormTitle writes the title straight to the window. Every translated title goes through it,
'@d       never through .Caption alone.
'@d   On Mac, both fall back on VBA's own MsgBox and on the Caption : what they keep there is not tested.


'@d#4. Transversal / 4.04 Number localization
'@d
'@d  THE PROBLEM
'@d    Excel's decimal separator depends on the locale ("," in French, "." in English). A number that
'@d    round-trips through a string (a series formula, a saved control value, a backup cell) must not
'@d    depend on it, while the user must see the number written the way the map's language writes it.
'@d    mxMapsNumbersUtils (ThisWorkbook > mxMaps > mxMapsNumbersUtils) handles both sides.
'@d
'@d  WHAT IS STORED
'@d    SetDecimalSeparatorToDot normalizes a number to "." before the code builds or stores it : the
'@d    series literal values and the bubble maximum in mxDataChart, the control values mxUForm saves.
'@d    "." is therefore the only stored form. SetDecimalSeparatorToComma does the inverse ; no shipped
'@d    module calls it.
'@d
'@d  WHAT IS SHOWN
'@d    FormatValue writes a value in the convention of the map's language, whatever the locale of the
'@d    computer : it groups the thousands and places the decimal separator itself, then adds " %" for a
'@d    percent. LanguageSeparators gives the two separators : "." and "," in English, "," and a
'@d    non-breaking space in French, "," and "." in the other languages. A map in the source's own
'@d    language takes the convention of the interface language. The data labels
'@d    (mxDataChart>ComposeDataLabelCaption), the legend bounds (mxLegendShapes>FormatBound) and the
'@d    shapes' texts (mxMapShapeText>SetNumberFormat, >SetValueText) go through FormatValue.
'@d    SetNumberFormatPercent adds or removes the percent suffix of a number format. A shape keeps its
'@d    digits count and its percent flag in the attributes DIGITSCOUNT and ISNUMBERFORMATINPERCENT
'@d    (see 2.07).
'@d
'@d  "NOT DEFINED" MARKER
'@d    A missing data value is the localized "not defined" marker : IsNotDefined compares a value with
'@d    GetText("WKS_DTASHEET_CLL_VLUE_NOTDEFINED"). The code treats that value as absent, never as zero
'@d    (mxDataChart>SeriesLiteralValue, mxSectorShape>SetText, mxMapShapeText>InitText ; see 1.12).


'@d#4. Transversal / 4.05 Fail-loud and error propagation
'@d
'@d PRINCIPLE
'@d   Errors propagate, they are never swallowed unless on purpose.
'@d   Most procedures have `On Error GoTo ErrH:` whose handler re-raises the error so it propagates up the
'@d   call chain ; the topmost handler shows it once.
'@d   Two central helpers (fmodErrorsFunctions) :
'@d     fmodErrors_RaiseError(errNo, src, proc, desc, lineNo)
'@d       - every proc's ErrH : re-raises, appending "Class.Procedure" (and the line number on the first
'@d         raise) to Err.Source.
'@d     fmodErrors_DisplayError(...)
'@d       - the top handler only (event roots, UI entry points) : shows the error once. The dev build shows
'@d         the full proc chain + line number. The User build appends that detail to MapeXlsm_errors.log,
'@d         next to the add-in (one generation kept past 1 MB), and shows one translated sentence with a
'@d         short code (MX<n> for a product error) and the log path ; the errors whose description is a
'@d         sentence written for the user (SOURCESHEETNOTFOUND, SVGPATHUNKNOWNTOKEN) show it as it is. When
'@d         the log cannot be written there, the entry goes to the user's own folder
'@d         (fmodFilesFunctions>GetPersonalDir) with the reason ; when that fails too, the full detail and
'@d         both reasons are shown.
'@d
'@d THE HANDLER PATTERN
'@d   Sub Foo()
'@d       On Error GoTo ErrH:
'@d       ... body ...
'@d       Exit Sub
'@d   ErrH:
'@d       fmodErrors_RaiseError Err.Number, Err.Source, "MyClass.Foo", Err.Description, Erl
'@d   End Sub
'@d   -> at the top the chain reads : line number, then Foo <- Bar <- ... <- Root.
'@d   A normal flow that falls into ErrH for lack of Exit Sub relays 0, and Err.Raise 0 raises #5 : check
'@d   the Exit before the label at every edit.
'@d
'@d Capture Err first
'@d   An ErrH that does anything before relaying (a rollback, a flag reset, a cleanup) captures
'@d   Err.Number / Source / Description / Erl in locals as its very first statement : every On Error
'@d   statement resets Err. Relaying 0 raises #5 from fmodErrors_RaiseError, out of any handler - a #5 whose
'@d   stack is shorter than the real call chain is the signature. Models : mxMaps>LoadMap,
'@d   mxMaps>ProcessNewMap.
'@d   A rollback passes the object it holds, never a re-resolution through ActiveSheet / ActiveWorkbook,
'@d   which in an error state returns Nothing or the wrong object. An On Error Resume Next is bounded to
'@d   the single statement that may legitimately fail.
'@d   Excel restores ScreenUpdating and DisplayAlerts by itself, never EnableEvents : a procedure that turns
'@d   events off captures the flags at entry and restores them on both exits, ErrH included.
'@d
'@d STATELESS CHAIN (why no module flag)
'@d   Chain position is read from Err.Source (has it already got an injected newline), not from a
'@d   module-level "already used" flag. Rationale : a swallowed / aborted chain cannot leak state into the
'@d   next error's dialog, as a global flag would.
'@d
'@d FAIL-LOUD RESOLVERS
'@d   Where absence is a real signal, the API fails loud rather than returning a tolerant Nothing :
'@d   e.g. mxMapsSheets>SetRequiredSheetByCodeName raises if the sheet is missing, vs the tolerant
'@d   SetSheetByCodeName which returns Nothing (see 2.01) ; mxMapSourceSheet>RequiredSourceSheet vs
'@d   SourceSheet. Never downgrade a required call to the tolerant one to "avoid an error", and never
'@d   dereference a tolerant one without a guard. After a mass replacement towards a Required* twin, reread
'@d   its new body (a self-call) and grep "Required... Is Nothing" (a guard that can no longer run).
'@d   A stored identifier is a constraint : when its container is not found, answer "not found", never the
'@d   first homonym.
'@d
'@d SET QUERY vs IDENTITY RESOLUTION
'@d   A query that selects a subset returns the empty set when nothing matches - its iterators then do
'@d   nothing, which is wanted (a level absent from a partial map is a legitimate state). An identity
'@d   resolution (Item(uid)) stays fail-loud. The line is query vs identity, not loud vs silent.
'@d   Collection.Item on an absent key raises #5 without naming the key : when the key is computed, name it
'@d   in the ErrH (the locals are still set at relay time).
'@d
'@d INFORMATION IS NOT AN ERROR
'@d   A state the user can fix (a read-only library, an existing matrix, a missing product library) is told
'@d   by a message and a clean abort, not an Err.Raise - and the check comes before any destruction : a
'@d   read-only workbook accepts every change in memory and only refuses the save.


'@d#4. Transversal / 4.06 Coherence invariants (constants kept in sync)
'@d
'@d Central index of the codebase's "keep these in sync" contracts. Each also lives in its own topic ;
'@d gathered here so an editor finds them in one place. Anchor on the symbol names, never on line numbers.
'@d
'@d 1. ATTRIBUTES TABLE - triple link  (mxMapShapes)
'@d    peTBL_LSKEYS_MSHPATTS (enum order) = strings in InitMapShapesAttributesTable = ceRNG_BACKUP_COL
'@d    (backup columns, mxMapBackupSheet). Legends : the list names of the legends table (mxLegendShapes)
'@d    = the ceRNG_BACKUP_COL_LEGENDS_* members (mxMapBackupSheet). See 2.07 / 2.06.
'@d
'@d 2. COLINDXS enums duplicate a sheet-range enum - keep both in sync on any layout change
'@d    peFCT_TRNSMX_COLINDXS (mxMapsLocalizer) = ceRNG_TRNSMX_COL (mxMapsTranslationAuthoring, and its
'@d      twin in xdevImportSVG)
'@d    peFCT_GLISTS_COLINDXS  = the groups block of ceRNG_GLISTS_COL (mxMapsGroupsListSheet)
'@d    taxonomy array indexes = ceRNG_MPSTXO_COL (mxMapsTaxonomySheet)
'@d    reference data array indexes = ceRNG_CDSPCS_COL / ceRNG_SCTTYP_COL (mxMapsCodeSpacesSheet)
'@d    The groups-list frame (5 key columns, 2 label columns, the reserved group column header) is shared
'@d    by the reader, the generator and the matrix control (see 1.021).
'@d
'@d 3. 1-based enums (gpcTable keys are 1-based) - never rebase to 0
'@d    peTBL_LSKEYS_MSHPATTS (mxMapShapes), ceTBL_LSKEYS_DSHPTYPS_BACKUP (mxDataShapeTypes),
'@d    ceTBL_LSKEYS_UFDCHOIC_BACKUP (ufDataChoice), ceTBL_LSKEYS_UFCTROLS_BACKUP (mxUForm).
'@d
'@d 4. PERSISTED STRINGS AND APPEND-ONLY LAYOUTS - a stored value is a contract
'@d    The csKEY_* values of mxMapColoring (the SettingsForColoring keys) are never renamed. The backup
'@d    rows (ceRNG_BACKUP_ROW_MPSETUP / ceRNG_BACKUP_ROW_PROJECT) and the source settings rows are
'@d    appended at the end of their enum, so an older sheet reads an empty cell as the default. The
'@d    groups-list mode tokens ("TAGS" / "PARTITION") and the code-space tokens are language-invariant.
'@d    The model token sctClr, which the form names grpClr on the group level, enters the ShapeUIDs (1.10).
'@d    A column inserted into a backup block shifts every following block : append only.
'@d
'@d 5. Twin sheets / mirrored builders
'@d    not a source and its matrix : MapS<n> and MapT<n> are unrelated, the pointer is the only link (2.01).
'@d    Static / dynamic group sources mirror InitStatic / InitDynamic (mxSectorsGroups) ; mxAppEventsManager's reload guard lives
'@d    in coAppEvent_SheetActivate and coAppEvent_WorkbookActivate. Twin procedures drift like tables :
'@d    fixing a pattern obliges grepping its twins. See 2.01 / 1.02 / 3.11.
'@d
'@d 6. TWINNED CONSTANTS AND HELPERS (deliberately NOT factored)
'@d    The library marker constants (csLIBTECH_SHEET...) in mxMapsLibrary and mxMapsLibraries - a Public
'@d    Const of a class is not visible outside ; csFILENAME_PRODUCT and csFILENAME_REFERENCE
'@d    (mxMapsLibraries) and the build tool's copies (xdevBuildAddIn, self-contained) ; the marker sheet
'@d    and its version row (mxMapsLibrary / xdevBuildAddIn, clLIBTECH_ROW_VERSION) ; the custom document
'@d    properties MapeXlsmVersion, MapeXlsmBuild and MapeXlsmReleaseDate (ThisWorkbook / xdevBuildAddIn) and the two library
'@d    hashes (mxMapsInstallation / xdevBuildAddIn) ; GetTempDir (fmodFilesFunctions) and TempDirLong
'@d    (xdevBuildAddIn). A note stands on both sides.
'@d
'@d 7. Add A DataShapeType = edit many sites + 2 enums
'@d    peOBJ_MTYPES_DSHPTYPS + peOBJ_MTYPES_LGDTYPES + mxMapsChartTypes / mxDataChart / mxDataShapes /
'@d    mxDataShapeTypes / mxDataSeriesLabel / mxUfCtrlEventsHFormatting2 / mxLegendShapes
'@d    (LegendTypeOfDataShapeType). The full list : 1.05 ; the legend side : 1.08.
'@d
'@d 8. Hard-coded ID codes other code depends on  (mxMapIDsHandler)
'@d    serials "00" / "_D00" / "_C00" / "_D01" (immutable) / "____" ; the synthetic prefix literals long
'@d    enough for the widest source. See 4.02.
'@d
'@d 9. Chart series index in sync
'@d    mxDataChart keeps the stored SeriesCollectionIndex valid for later index-based series access.
'@d    See 1.05.
'@d
'@d 10. NAMES THAT NO COMPILER CHECKS
'@d    Renaming a module or a procedure renames neither the "<Module>.<Proc>" strings of its ErrH, nor the
'@d    Methods table of its class header, nor the Invoked lines that cite it, nor a late-bound
'@d    Application>Run("<Module>.<Proc>"), nor the onAction strings of generated ribbon menus. A ribbon
'@d    callback lives in two places : the VBA and dist/ribbon/customUI14.xml. Renaming a Function does not
'@d    rename its return assignments either (an old "<Name> = x" left in the body becomes a call). Re-grep
'@d    after every rename or extraction - case-insensitively, as VBA is.


'@d#4. Transversal / 4.07 macOS port (Win32 dependencies)
'@d
'@d  STATUS
'@d    Every Win32 Declare of the shipped modules is #If-Mac-guarded, so the add-in loads on Mac Excel
'@d    (2016+, VBA7 only there). The xdev* modules, out of the user build, are not.
'@d    Windows behaviour is unchanged ; the Declares left stay #If-VBA7-guarded (PtrSafe / LongPtr)
'@d    for 32- vs 64-bit Windows.
'@d
'@d  WIN32 DEPENDENCIES LEFT
'@d    Three shipped modules still call Windows. Each line below names the module that holds the Declare,
'@d    then the Windows DLL that the Declare names (Lib "..."), then the function it calls and what the
'@d    module uses it for.
'@d    mmodCustomRibbon          -> kernel32 : CopyMemory (RtlMoveMemory)  (IRibbonUI pointer recovery)
'@d                              -> kernel32 : Set/GetEnvironmentVariableW (the pointer kept in the Excel
'@d                                            process environment, which survives a VBA reset)
'@d    mxUfActiveControlWatcher  -> kernel32 : Sleep                       (paces the control-watch loop)
'@d    mxMapShapesEventsWatch    -> user32   : GetCursorPos                (cursor filter, shape watcher)
'@d
'@d  Mac behaviour of the #If-Mac-guarded code
'@d    Ribbon (CopyMemory, environment) : an IRibbonUI cannot be rebuilt from a raw pointer on Mac,
'@d        and nothing is kept (RibbonPointerSave does nothing there). If the VBA state is ever reset,
'@d        moRibbon is lost and the MapeXlsm tab freezes until Excel restarts (onLoad fires once per
'@d        session). Crash-recovery case, not a normal path.
'@d    Control watcher (Sleep)  : the watch loop runs DoEvents-only on Mac (slightly higher CPU
'@d        while a watched form is open) - cosmetic.
'@d    Shape watcher (whole CommandBars.OnUpdate pillar) : Excel exposes no shape-selection event,
'@d        and CommandBars has no events on Mac -> Windows-only. On Mac all interactive shape events
'@d        (Selected / Deselected / ShapeOnAction / geometry / ZOrder / Visibility / group) are
'@d        inert.
'@d    Single-instance guard : pure object model (Application.AddIns2, Workbooks(name), a document
'@d        property), chosen over a process environment variable so that it holds on Mac too ; AddIns2
'@d        on Mac Excel is not tested. The installation check reads bytes (ReadFileBytes) and hashes
'@d        in pure VBA : Mac-safe. INSTALL.txt does not cover Mac yet.


'@d#4. Transversal / 4.08 Object lifecycle and memory teardown
'@d
'@d PRINCIPLE
'@d   VBA does not destroy objects, it counts references. `Set x = Nothing` only decrements ;
'@d   Class_Terminate fires when the count reaches zero, and there is no cycle collector.
'@d   Consequence : a counter that does not fall back proves a reference survives - never anything else.
'@d   And every `Set X.Parent = Me` written somewhere obliges a `Set X.Parent = Nothing` somewhere else, or
'@d   the pair is immortal by construction.
'@d
'@d THE CYCLES, ALL WIRED AT CONSTRUCTION
'@d   The model is a composition tree whose children hold their parent back : most classes carry
'@d   cpParentMap, many also cpParent, so collections hold the map twice. On top of that, these pairs hold
'@d   each other and are broken nowhere by default :
'@d     shape <-> its mxMapShapeText          (the five shape families, wired in each Add*)
'@d     mxDataShape <-> its mxDataChart
'@d     mxDataChart <-> DataSeriesCollection / DataSeriesLabels   (Class_Initialize)
'@d     mxDataSeries <-> its mxDataSeriesPoints                   (AddMxDataSeries)
'@d     mxDataSeriesPoints <-> its points, DataSeriesLabels <-> its labels
'@d     mxDataShapes <-> DataShapesFormatter                      (Class_Initialize)
'@d     mxDataShapeType <-> its tokens                            (AddToken)
'@d     mxUForm <-> its control dispatchers                       (RegisterControlAsMxControl)
'@d
'@d THE RELEASE CONVENTION
'@d   Every cycle owner exposes a Release* procedure : ReleaseMap, ReleaseWatching, ReleaseChart,
'@d   ReleaseSeries, ReleaseType, ReleaseUForm, ReleaseControls(s), and the per-item ReleaseLegendShape /
'@d   ReleaseDataShape / ReleaseSectorShape / ReleaseBackgroundShape / ReleaseGeoCodedShape used by both
'@d   Remove and Clear.
'@d   N.B : `Release`, `AddRef`, `QueryInterface` (IUnknown) and `Invoke`, `GetTypeInfo`, `GetIDsOfNames`
'@d   (IDispatch) are reserved - VBA refuses them as member names, hence the ReleaseXxx spelling everywhere.
'@d
'@d ReleaseMap - two passes, and the order is not negotiable
'@d   1. unhook the shape watcher first (it holds MapShapes through a WithEvents field, and a watcher left
'@d      hooked keeps running its CommandBars diff for the rest of the session) ;
'@d   2. Empty every container - this is the cycle breaker : items fall to zero references and release their
'@d      own Parent / ParentMap as they die ;
'@d   2bis. sever the upward links (Parent and ParentMap) of the containers themselves ;
'@d   3. null every reference, including cpMapIDsHandler ;
'@d   4. the Excel objects, then 5. the upward reference to mxMaps.
'@d   Emptying must come first : a container nulled while still holding its children simply survives with
'@d   them. The procedure is deliberately tolerant (it also runs on workbook close, where an error dialog is
'@d   worse than a swallowed error).
'@d
'@d The Remove / Clear twin rule
'@d   A collection exit is not a teardown. `ciXxx.Remove key` drops the item but leaves it alive - and out
'@d   of reach of the Clear the owner will call later. Every Remove must therefore release what it removes,
'@d   through the same private ReleaseXxx its Clear uses.
'@d   RULE : fixing a Clear obliges opening its Remove twin in the same pass.
'@d   Mirror trap : a Clear that does `Set <loop variable> = Nothing` nulls the local variable and cuts nothing.
'@d
'@d DERIVED CACHES ARE INVALIDATED BY WHAT THEY DERIVE FROM
'@d   mxMapShapes (its index) and the lists of mxLayer are both lazy, rebuilt at their first read. A cache
'@d   derived from another must be invalidated by it : mxMapShapes>Update invalidates every layer, or a
'@d   layer keeps the keys of a regrouped map and mxMapFormatter>Order fails on Collection.Item.
'@d   The same holds for the cached attribute arrays of a source (invalidated with its identity and by
'@d   RelabelMap) and for the services' session caches (2.09 / 1.026).
'@d
'@d USERFORMS - THE ONE EXCEPTION
'@d   Never destroy an object holding WithEvents sinks on MSForms controls from UserForm_Terminate : Unload
'@d   has already destroyed the controls, VBA must then unhook the sinks, and Excel crashes. Sequence in
'@d   force :
'@d     QueryClose (last event before Unload) : unhook the ten sinks of every dispatcher and break the
'@d       dispatcher <-> wrapper cycle. Release nothing here - dropping a plain MSForms reference during a
'@d       system close crashes Excel too ;
'@d     Terminate : mxUForms>Remove severs the links to the map and parks the wrapper ;
'@d     later, on a clean stack (AddUForm, Clear, coAppEvent_SheetActivate) : the full teardown, gated by
'@d       cbAreControlsReleased so it only runs on proven-unhooked sinks.
'@d   Deregistering a control is done by identity (mxCtrl.CurrentControl Is oControl), never by name : the
'@d   registration key is the name borne at registration time, and renumbering renames controls afterwards
'@d   - a lookup by name silently finds nothing.
'@d   Two dead ends, established and not to be reproposed : Hide instead of Unload (every form is modeless,
'@d   so nobody ever unloads it), and reusing dispatchers across openings (assigning a new control unhooks
'@d   the dead one first - same crash).
'@d
'@d MAPS-LEVEL SERVICES
'@d   The services hold no cpParent : no mxMaps <-> services cycle exists, and the
'@d   model root dies like any refcounted object once every holder lets go. The lifetime warning holds : a
'@d   service lives for the whole session, so it has no releaser - never give one a reference down to a map,
'@d   and no "just in case" slot. A session cache in a service holds data, never a map (see 1.01).
'@d   Never reach a service through ThisWorkbook.Maps from code running during mxMaps construction.
'@d   At the end of the session, mxMaps>ShutDown closes the libraries then releases the model.
'@d
'@d PROVING IT : THE INSTANCE COUNTERS
'@d   A lifetime hypothesis is measured before any fix : static reading does not find leaks. Class_Initialize /
'@d   Class_Terminate increment and decrement a Public counter declared in xdevSmokeTest, all under
'@d   `#If mxDEBUG` - the module is excluded from the User build, so without the guard the delivered add-in
'@d   would not compile. The harness that reads them (SmokeBaseline / SmokeCheck) : see 4.10.
'@d   Mechanical traps : the Counters() / Labels() arrays are parallel, indexed by position (edit both, at the
'@d   end) ; never two globals one letter apart (singular / plural -> suffixes Core / Coll) ; InstanceCounts
'@d   is capped by the 25 line continuations of VBA.
'@d   READING KEY : ReleaseMap nulls cpMapIDsHandler, so a surviving map no longer holds its handler. An
'@d   IDsHandler left standing therefore proves that an orphan holds the pair ParentMap + MapIDsHandler -
'@d   which, in a codebase where almost every class carries both, narrows the search to the graph classes at
'@d   once.
'@d   TWO TIERS : a counter on a collection member names the culprit ; counters on the collections and their
'@d   parents draw the perimeter.
'@d   LIMIT : counters say what survives, never who retains it. Against an internal cycle they are enough ;
'@d   against a single outside reference, isolate outside the project. And a figure produced by
'@d   instrumentation absent from src proves nothing.


'@d#4. Transversal / 4.09 Performance model (the four COM cost families)
'@d
'@d   A cost is found by accumulated Timer probes, never by reading. The Timer's granularity of about
'@d   15 ms is unbiased over thousands of calls : per-phase totals are trustworthy, per-call averages are
'@d   not. Measure before fixing, measure after. Excel degrades over a test session : compare only
'@d   measures taken in one fresh session.
'@d
'@d THE FOUR FAMILIES
'@d   1. Per-element COM calls - a shape property write triggers a redraw ; Placement re-anchors on the
'@d      grid ; TextFrame2.AutoSize measures and resizes ; renaming a shape revalidates name unicity
'@d      against every shape of the sheet. And oSheet.Shapes(sName) is a linear scan : resolving N shapes
'@d      by name is O(n2) -> build a name->shape dictionary in one pass (Shapes.Range(array) pays the same
'@d      scan).
'@d   2. Application>* in a loop (Match, WorksheetFunction) - one COM round-trip with full array
'@d      marshalling per call -> keyed dictionary indexes instead. Application>Match is O(N) per call (727x
'@d      slower than the gpcSortableList key index at 20 000 keys, quadratic in a growing list) and it is
'@d      not an exact search on text : * and ? stay wildcards, ~ escapes the next character.
'@d      Calibration : one WorksheetFunction call costs ~3.3 us - 300 000 calls for one second.
'@d   3. Element-by-element 2D array growth - VBA cannot ReDim Preserve the first dimension, each append
'@d      rebuilds the array -> geometric growth, logical count (cpCount) separate from physical size,
'@d      single final trim. ReDim Preserve inside a loop is O(N2).
'@d   4. Uselessly transported volume - unbounded range reads embarking coord (32 000 chars per cell),
'@d      string concatenation in loops, whole-file re-reads, UBound(oCtrl.List) marshalling a whole list
'@d      for a count, a sheet whose UsedRange keeps ghost rows.
'@d
'@d SCALING TO 35 000 OBJECTS  (two signatures that collapse between 4 000 and 35 000)
'@d   An Integer counter over rows overflows at 32 768 (#6) : every row counter is a Long. A Collection has
'@d   no Exists : emulating it by On Error costs one exception per absent key (mxSectors keeps a parallel
'@d   dictionary index). A generic dedup-and-sort whose consumer feeds a dictionary is pure cost.
'@d   What does not scale is avoided rather than optimized : partial drawing instead of mass drawing (see 1.11),
'@d   a tree rendering its viewport only (see 3.07), a catalogue that never reads a source row (see 1.026), a closed
'@d   library read without opening it (see 2.09).
'@d
'@d COROLLARIES IN FORCE
'@d   At load the shape already carries its state (it was saved with the workbook) : every format / geometry
'@d   / name / text write is redundant -> LoadingInProgress guards, read-before-write. Deferred index
'@d   rebuild : mxMapShapes>Update only flags cbIndexIsUpToDate, PopulateIfNeeded rebuilds at first read -
'@d   every read goes through an accessor, every family mutation calls Update. Progress bar :
'@d   UpdateLastMessage rewrites the last line (AddMessage creates two MSForms controls per call), refresh
'@d   throttled to the displayed percent. A long operation
'@d   without any window reads as a freeze : ufWaitMessage when there is nothing to count.
'@d   Group / Ungroup resets children's Placement to xlMoveAndSize (restore after ungroup) ;
'@d   Worksheet.DrawingObjects.Placement bulk-assign is very slow and ShapeRange.Placement cannot
'@d   bulk-assign at all - the fastest form is a loop on Selection.ShapeRange after
'@d   Shapes.SelectAll. Range(indexes).Group is deferred : the call returns, the real build follows and
'@d   takes seconds on a large map. Do not re-optimize any of these without measuring.
'@d
'@d TWO RULES OF A DRAWING
'@d   - a matrix codename is resolved once per pass (mxMapLabels>ResolveInto), never per sector and per
'@d     language - each resolution walks every sheet of the library ; the code spaces per level are
'@d     cached and validated on their content (mxMapSourceSheet>LevelCodeSpacesDictionary) ;
'@d   - a gpcTable is loaded in a block (gpcTable>FromArrays, its twin mxData>FromArrays), never cell by
'@d     cell (AddToList costs about 150 us a cell).


'@d#4. Transversal / 4.10 Smoke tests and the non-regression recipe
'@d
'@d THE HARNESS (xdevSmokeTest - dev only, its counters only exist under mxDEBUG)
'@d   SmokeBaseline captures the instance-counter state (add-in freshly opened, no map) ; SmokeCheck
'@d   "<label>" compares and prints OK or the drift. The pair frames every scenario of the recipe,
'@d   including those no macro can play (the wizards are modal).
'@d   Scripted scenarios :
'@d     SmokeMapLoadCycle                opens a workbook holding a drawn map and closes it
'@d                                      (LoadMap + RemoveAllWorkBookMaps, no userform)
'@d     SmokeDrawMapEndToEnd             headless draw, no representation
'@d     SmokeDrawMapWithRepresentation   headless draw + data sheet + representation
'@d     SmokeModifyRepresentation        remove one data / remove the representation / change the chart
'@d                                      type (peFCT_SMKTST_MDFACTNS)
'@d     SmokeFullCycle                   draw + modifications + teardown, StepCheck after each stage
'@d                                      (bSkipModifications to isolate)
'@d   The three drawing scenarios take an optional groups-list codename and group ID : the headless draw
'@d   then produces a grouped map (a group ID without its list raises).
'@d   Plus two dumps : SmokeDumpChartSeries, and xdevControlsFunctions>SmokeDumpMxControls. The operating
'@d   manual is the module header ; the sequences below are the recipe.
'@d
'@d HOW TO READ A SEQUENCE (three rules, before running any)
'@d   Run from the Immediate window, one line at a time ; [MANUAL] marks a human step.
'@d   A drift printed after a build stage is the map's nominal footprint, not a leak ; the verdict is the
'@d   return to base after the teardown, and nothing else.
'@d   Two identical stages must print identical footprints : any growth between two runs of the same stage
'@d   is a leak per cycle, even if the session still ends clean.
'@d   The resting baseline itself is not zero : gpcTbl=1 / gpcSLst=2 is the i18n service (mxMapsLocalizer
'@d   holds the Localized_Strings table for the whole session ; one list per language column).
'd@   Adding a language raises it by one - the baseline tracks the sheet, it is not a magic number.
'@d
'@d Sequence 1 - representation lifecycle, step by step (the reference battery)
'@d   SmokeBaseline
'@d   SmokeDrawMapWithRepresentation "MapS0005", "Test", xlColumnClustered
'@d   SmokeCheck "apres dessin"                'nominal footprint - note it
'@d   SmokeModifyRepresentation peFCT_SMKTST_MDFACTN_REMOVEONEDATA
'@d   SmokeCheck "apres retrait donnee"        'exercises DeleteSeriesFromChart -
'@d                                            'start non-pie : a pie never reaches it
'@d   SmokeModifyRepresentation peFCT_SMKTST_MDFACTN_CHANGECHARTTYPE, xlPie
'@d   SmokeCheck "apres changement type"       'crosses a family : exercises the
'@d                                            'DataShapeTypes remove/add path
'@d   SmokeModifyRepresentation peFCT_SMKTST_MDFACTN_REMOVEREPRESENTATION
'@d   SmokeCheck "apres retrait representation" 'Lgd must fall
'@d   [MANUAL] delete the map sheet
'@d   SmokeCheck "apres suppression"           'must be OK - this is the verdict
'@d
'@d Sequence 2 - the same, in one line (self-baselines, StepCheck after each stage)
'@d   SmokeFullCycle "MapS0005", "Test", xlColumnClustered
'@d   'bisect variant, when a stage drifts - draw and teardown only, nothing in between :
'@d   SmokeFullCycle "MapS0005", "Test", xlColumnClustered, , , True
'@d
'@d Sequence 3 - workbook load / close, fully automatic (LoadMap + RemoveAllWorkBookMaps)
'@d   SmokeMapLoadCycle "C:\...\WorkbookHoldingADrawnMap.xlsx"
'@d
'@d Sequence 4 - manual close, the branches no macro can play
'@d   SmokeBaseline
'@d   [MANUAL] open a workbook holding a drawn map, activate the map sheet
'@d   SmokeCheck "carte chargee"               'nominal footprint
'@d   [MANUAL] close the workbook, answer cancel
'@d   SmokeCheck "fermeture annulee"           'same footprint : the map must not be released
'@d   [MANUAL] close the workbook, answer Don't save
'@d   SmokeCheck "apres fermeture"             'must be OK
'@d
'@d Sequence 5 - reload growth (rule three applied)
'@d   SmokeBaseline
'@d   [MANUAL] activate the map sheet
'@d   SmokeCheck "chargement 1"
'@d   [MANUAL] activate another sheet, then the map sheet again
'@d   SmokeCheck "chargement 2"                'must be identical to "chargement 1"
'@d   [MANUAL] close the workbook (don't save)
'@d   SmokeCheck "apres fermeture"
'@d
'@d Sequence 6 - userforms sweep, on a map carrying a representation
'@d   SmokeBaseline
'@d   [MANUAL] load the map            -> SmokeCheck "reference"
'@d   [MANUAL] open then close (X) each form : ufFormatting2, ufReloadShapesAttributes,
'@d            ufGroupsModification, ufShapesVisibility, ufDataChoice
'@d   SmokeCheck "apres formulaires"           'must equal "reference" - UForm and
'@d                                            'Dispatch back to their loaded level
'@d
'@d Sequence 7 - a grouped map (groups list + group)
'@d   SmokeBaseline
'@d   SmokeDrawMapWithRepresentation "MapS0015", "Test", xlBubble, "Grps0003"
'@d   SmokeCheck "carte groupee"               'the group coloring path (1.10) runs at the data step
'@d   [MANUAL] delete the map sheet
'@d   SmokeCheck "apres suppression"           'must be OK
'@d
'@d THE WIZARD-BYPASS CONTRACT (what makes headless drawing possible - xdevSmokeTest>DrawMapHeadless)
'@d   What the wizard poses before DrawMap holds in a few assignments : close the previous map
'@d   (UnSetActiveMap, ActiveMap = Nothing) ; MapDrawingInProgress = True ; a map template sheet (SetNewSheet,
'@d   events cut there only) ; AddMap -> ActiveMap ; on SourceSheetForNewMap : ResetNewMapVariables (it also
'@d   re-arms the source resolution mode), SourceSheetCodeName, SourceSheetName, AreGroupsStatic, Parent /
'@d   ParentMap, SetPaddedIDLengthFromSettings, GroupID (the default group, or the list and the group),
'@d   SelectedGroupedIDs ; on the map, BackgroundChoice, AreInlandWatersDrawn, AreSourceLandsDrawn ; then
'@d   DrawMap and SetActiveMap. The rest of ufMapChoice is tree and choices.
'@d   ufMapsInfos poses nothing (it previews on a scratch map).
'@d   ufDataChoice is piloted, not replaced : InitDTypesAndDTypeTokens iterates the real MSForms controls,
'@d   there is no headless equivalent - legal because every form is modeless (Show returns). The form is
'@d   placed off-screen, not hidden : Show stays a real Show, no extra event fires.
'@d
'@d TWO RULES OF PILOTING A FORM
'@d   UserForm_Activate is deferred behind the running macro (like WorkbookActivate) : piloting a form right
'@d   after Show works on a wrapperless form with empty combos -> DoEvents after Show. "Pressing the button"
'@d   = Unload uf, nothing else : the button only unloads, all the work (InitDShpTypesDataDShapes,
'@d   controls-table persistence, InvalidateDataControls) lives in QueryClose - calling Init directly then
'@d   forcing a neutral close executes a third of it, and the next reload raises 9. Probes : see 4.11.
'@d
'@d   N.B : a WithEvents assignment does not keep its sink alive, and destroying an MSForms control
'@d   leaves nothing behind, even with its sink still advised.
'@d   See 4.08 for the counters this harness reads.


'@d#4. Transversal / 4.11 Dev tooling map
'@d
'@d   DEV ONLY : every xdev* module is excluded from the User build. An xdev* may call delivered code,
'@d   never the reverse. The operating manual of a tool is its module header : this topic is only the map.
'@d
'@d BUILD AND RELEASE  (xdevBuildAddIn)
'@d   SELF-CONTAINED : it imports addin\vba\ itself, so it neither calls nor compiles against any addin\vba\ module - an
'@d   enum constant of another module would be a compile dependency. A helper useful on both sides is
'@d   twinned on purpose (TempDirLong / GetTempDir, see 2.11).
'@d   MakeXlsmSeed              regenerates the code-less .xlsm seed from the working .xlam
'@d   BuildAddinUser / BuildAddinDev  seed -> import addin\vba\ (the User build skips xdev*) -> .xlam ; stamps
'@d                             the version into both libraries, and the version, build variant and
'@d                             library hashes into the add-in (StampBuild) ; the dev build archives the
'@d                             PRODUCT and REFERENCE libraries when they changed ; the User build
'@d                             writes the release zip (PackageRelease)
'@d   xdevArchiveLibraries      on-demand versioned snapshot of the two shipped libraries (libraries\ of the
'@d                             repository) and of the user's MySources
'@d   xdevCheckSeedFresh / xdevCheckRepoLayout   drift checks
'@d   Release : the seed is made from a new workbook, so a built add-in never carries the mxDEBUG
'@d   compilation argument. The ribbon customUI is extracted / injected by dist/scripts/build/extract-ribbon_xml.ps1
'@d   and inject-ribbon_xml.ps1 ; the XML is CRLF, rewrite it in binary. hash-file.ps1 and zip-folder.ps1, in
'@d   the same folder, serve StampBuild and PackageRelease.
'@d
'@d THE WORKBENCH
'@d   The working add-in lives in _workbench, beside the repository and outside it, with _tmp_src, the
'@d   staging folder of xdevImportModules. The repository is found by its content, whatever its name : the one
'@d   sibling folder holding addin\ and libraries\ (xdevBuildAddIn>RepoBesideWorkbench, which raises ;
'@d   mxMapsLibraries>DevLibrariesFolder, its twin, which answers "" and leaves the startup check to report).
'@d   The archives - the sources before each export, the replaced add-ins, the library versions - go to
'@d   _archives_dev, beside the repository (xdevBuildAddIn>ArchiveFolder).
'@d
'@d SOURCES ROUND-TRIP
'@d   xdevImportModules>xdevReimportTmpSrc reimports every module staged in _tmp_src, one at a time, keeping a
'@d   restorable copy of what it replaces (self-contained too : it runs while components are removed). It
'@d   tears the add-in's live objects down first, as xdevImportCodeEdits does below.
'@d   Sources are cp1252 + CRLF : any tool that rereads them as UTF-8 destroys functional bytes.
'@d   xdevImportCodeEdits>ApplyCodeEdits applies the text edits of _tmp_src\code_edits.txt to the modules,
'@d   in place : each edit replaces a block found by its content, and all of them are played in memory
'@d   before anything is written. The add-in's live objects are torn down first, as rewriting the class of a
'@d   live object keeps Excel from quitting ; xdevUtils>ResetMapsAndAppEvents creates them again.
'@d   xdevImportUserDoc>ImportUserDoc writes the texts of _tmp_src\user_documentation.tsv into the user
'@d   documentation sheet : nodes found by NodeID, columns by header, everything checked before the first
'@d   cell is written. It does not create a node.
'@d
'@d CODE AND DOCUMENTATION
'@d   xdevCodeFunctions         xdevListClassTables (every class-header table to a sheet, with a Declared
'@d                             column exposing the ghosts), ListProceduresWithComments,
'@d                             ExtractStringLiteralsPerProcedure, ReplaceTextInCodeModules
'@d   xdevDocFunctions / xdevUfDocumentation   this documentation's reader : the '@d / '@w streams, the
'@d                             Reference tree built from the Hierarchy lines, go-to-reference in the VBE.
'@d                             A '@d title must read "<layer> / <topic>" with one of the four layer names
'@d   dist/scripts/dev/lint_vba.py   pre-commit linter (pyVBAanalysis + in-house classification) ; its known gaps
'@d                             are neutralized by the classification, only the Signal tab needs the eye
'@d
'@d FORMS AND I18N
'@d   xdevControlsFunctions     xdevListFormattingControls, xdevDumpFormControls, xdevCheckControlNames,
'@d                             SmokeDumpMxControls, CopyControls (designer migrations)
'@d   xdevI18nFunctions         xdevAuditLocalizedStrings, xdevAuditFormI18nKeys (the keys a form derives
'@d                             from its control names, see 4.03), xdevAuditUiOverflow (the captions that
'@d                             do not fit their control in one language)
'@d
'@d TESTS AND PROBES
'@d   xdevSmokeTest             the instance counters and the non-regression recipe (see 4.08 / 4.10)
'@d   xdevRubberduckTests       Rubberduck unit tests (gpcSortableList, gpcTable round-trips, geocoded
'@d                             source validation)
'@d   xdevProjectObjectsTests   probes kept for reuse (xdevProbeGroupWidth, xdevProbeCodeSpaces,
'@d                             xdevProbeCodeLists, xdevProbeDetectCodeSpaces)
'@d   fmodCryptoFunctions       xdevTestCryptoAll, the staged self-test of the licence verifier : dev build
'@d                             only, under `#If mxDEBUG` ('workflow' 7.6)
'@d   xdevUtils                 scratch macros run by hand from the Immediate window
'@d   A probe is ported together with the code it measures, and written to survive : one raising term in a
'@d   Debug.Print loses the whole line.
'@d
'@d CATALOGUE PRODUCTION
'@d   xdevImportSVG             the scripted import and the seeded groups lists (see 2.05 / 1.021)


'@d#4. Transversal / 4.12 Licensing regime and its verification
'@d
'@d THE REGIME
'@d   The product ships under the MapeXlsm License 1.1 (SPDX LicenseRef-MapeXlsm-1.1). A copy with no
'@d   licence code is not "without a licence" : it runs under the personal-use terms of that licence,
'@d   which is why mxMapsLicence>Describe names the regime in every case, valid licence or not.
'@d   peOBJ_MXTPES_LICTYPES : NONE (no code, or one that could not be trusted), COMMERCIAL (sold at the
'@d   published price), INSTITUTIONAL (sold on quote to a noncommercial organization) and TRIAL (free, an
'@d   evaluation the author extended). The two sold types grant the same rights : behaviour keys on
'@d   >IsPaidLicence and on the releases covered, never on which of the two it is. The payload signs the
'@d   type so that a licence names what was granted, and the field set of that payload is the contract
'@d   (see 'workflow' 7.6).
'@d   The first 30 days of an evaluation need no code : the MapeXlsm License grants them. A TRIAL code is
'@d   the author's written extension. It unlocks nothing - mention and protection stay - and replaces the
'@d   personal-use line of the credits box by "evaluation until" its date. That date travels in
'@d   UPDATES_UNTIL ; it is shown, never compared to the clock, so nothing stops when it is past.
'@d   A licence is perpetual and counted in seats. It covers every release published up to its
'@d   UPDATES_UNTIL date ; a later release still runs in full, but the product mention comes back. The
'@d   regime therefore knows three states : no licence, a licence that no longer covers this release,
'@d   a licence that covers it.
'@d
'@d ONE SEAM
'@d   Everything the regime changes asks mxMapsLicence, and nothing else reads the licence file. That
'@d   file is %APPDATA%\MapeXlsm\license.dat, holding the code exactly as it stands ; on Mac
'@d   >LicenceFilePath answers empty and >InstallLicence says so rather than failing blind.
'@d   >DebugForceValid is a property of the model, for development : nothing on disk ever grants
'@d   anything by itself.
'@d
'@d RELEASE COVERAGE
'@d   >CoversThisRelease compares UPDATES_UNTIL with the release date, never with the clock. The User
'@d   build stamps that date as the custom document property MapeXlsmReleaseDate
'@d   (xdevBuildAddIn>StampBuild), and ThisWorkbook>ReleaseDate reads it back : the two sides share a
'@d   property name, not a compilation dependency. Both dates are ISO strings and compare as strings ;
'@d   nothing converts them to Date, so no regional setting can interfere.
'@d   The answer is False without a paid licence. With one, any doubt answers True : a licence without
'@d   a date, an add-in without the stamp - the dev build never writes one - or a date that does not
'@d   read. A customer who paid is never penalized for a missing piece of data.
'@d   >ProductMentionIsMandatory states the rule every caller asks : Not >CoversThisRelease. >IsValid
'@d   keeps its single meaning - present, well-formed and signed - so that an honest licence that no
'@d   longer covers this release never reads like a forged one, and >LastError never reports it as a
'@d   fault.
'@d
'@d WHAT A LICENCE ALLOWS - exactly two settings, which do not behave alike
'@d   >ShowsProductMention and >MapsMustBeProtected are the only things a licence lets the user turn
'@d   off :
'@d     - the getter of the mention returns True without reading anything while the mention is
'@d       mandatory ; the getter of the protection does so only without a paid licence. A release
'@d       the licence does not cover brings the mention back, never the protection : re-locking the
'@d       sheets of a customer who paid would break workbooks already built ;
'@d     - otherwise the value is read from the user library (mxMapsLibraries>ReadUserSetting). The
'@d       setting belongs to the licensee, not to the product - the .xlam is replaced at each version
'@d       and never saved (see 2.09) ;
'@d     - an unset setting means "never answered" : the mention stays, the protection stays. The
'@d       licensee turns them off ; they are never off by default ;
'@d     - each setter raises (peERR_ERRHDL_CODENBR_LICENCEREQUIRED) where its getter does not read :
'@d       the mention while it is mandatory, the protection without a paid licence. Offering the
'@d       control then is a programming fault, not a user mistake : the form disables the control,
'@d       the setter raises (see 4.05).
'@d   mxMapsLibraries>SaveUserSetting formats the cell Text before writing : Excel would otherwise turn
'@d   "FALSE" into a Boolean, which CStr reads back in the system language.
'@d   mxBackgroundShapes>ComposeCreditsText consumes the mention, mxMapsSheets>ProtectMapSheet the protection,
'@d   and nothing else reads either setting. The credits box also carries the personal-use line
'@d   (PJT_MAPSLICN_OBJ_LBEL_PERSONALUSE) when no valid licence answers for the copy : a licensee whose
'@d   licence no longer covers this release gets the mention back, never this line.
'@d   Three refusals guard the credits box while the mention is mandatory, all keyed on
'@d   >ProductMentionIsMandatory : its deletion (mxMapShapes>cpMpShpsEventsWatch_Deleted), and its
'@d   hiding by the selection pane (>cpMpShpsEventsWatch_VisibilityChanged) and by the ribbon
'@d   (mmodCustomRibbon>SetMapItemVisible, which suspends the watcher). A licence that covers this
'@d   release lets the box go, and the deletion message reminds that the data attribution stays owed.
'@d   ufLicence>RefreshState applies the same rule : the mention box is disabled while the mention is
'@d   mandatory. The code box is always enabled : a licensee may renew before installing the release
'@d   the renewal covers.
'@d
'@d THREE LAYERS OF DEFENCE, AND WHY THE FILE ONE COMES FIRST
'@d   The observation that settles the order : a map opens without the add-in, and
'@d   that is the ordinary case - the map goes to a client. There, no watcher runs, nothing refuses and
'@d   nothing is reasserted, because there is no rendering at all. The protection, on the other hand,
'@d   is written into the file : it is the only one of the three that travels. Hence, in order :
'@d     1. the sheet protection, written in the file (mxMapsSheets>ProtectMapSheet) ;
'@d     2. the shape watcher, while the add-in is there (see 3.02) ;
'@d     3. the reassertion at every render.
'@d   The cycle is driven by the application events : mxAppEventsManager>coAppEvent_WorkbookActivate
'@d   frees every map sheet of the workbook (mxMaps>SetWorkbookMapsProtection False) so that the add-in
'@d   can work ; >coAppEvent_WorkbookBeforeSave protects them before every save and
'@d   >coAppEvent_WorkbookAfterSave frees them after ; >coAppEvent_WorkbookBeforeClose protects them
'@d   before its own save. When the add-in is unticked in the Add-ins dialog, the workbooks stay open without
'@d   it : ThisWorkbook>Workbook_BeforeClose protects them all (mxMaps>ProtectOpenWorkbooks).
'@d   Three rules of the save pair (BeginSaveProtection / EndSaveProtection) :
'@d     - only what it protected is freed (cNewlyProtected) : a map the user protected on purpose
'@d       (ribbon, watcher off) stays protected ;
'@d     - a save as is taken over : Excel raises BeforeSave before its dialog and no AfterSave when the
'@d       dialog is cancelled, which would leave the maps locked in the session. Excel's save is
'@d       cancelled and the sink shows xlDialogSaveAs itself (the classic dialog), freeing the maps
'@d       whatever the answer ; its inner save events are ignored (cbSavingByCode). xlDialogSaveAs works
'@d       on the active workbook : a Save As of another one keeps Excel's own path ;
'@d     - the active map's attributes are written and its watcher suspended across the save (putting
'@d       and removing the notice is a programmatic shape change, see 'workflow' 6.10) ; freeing marks
'@d       the workbook modified, so a successful save sets Saved back.
'@d   The disclaimer is a slanted text named "mxDisclaimer", put by mxMapsSheets>AddMapDisclaimer on
'@d   the map's own sheet - never ActiveSheet, where a workbook closing on its data sheet would pile
'@d   every notice - and taken off by >UnprotectSheet (>RemoveMapDisclaimer).
'@d   Both sides of that pair work on the sheet and never ask for a loaded map : freeing runs before the
'@d   maps are loaded, and a map never activated in the session - a hidden sheet, another tab - has no
'@d   model when the file is saved. The regime is read on mxMapsLicence, which answers for every map.
'@d
'@d FOUR FACTS ABOUT EXCEL PROTECTION  (none of them in Excel's documentation)
'@d   - Shape.Locked is unique per group, not per shape. And nothing has to be locked : a shape is born
'@d     locked, and nothing in the project unlocks one ;
'@d   - Protect DrawingObjects:=False does not make Excel honour each shape's .Locked - it is the
'@d     opposite. The sheetProtection element then carries no "objects" attribute at all, and nothing
'@d     protects the shapes ;
'@d   - an unprotect running afterwards leaves that element without sheet="1" : the signature of a
'@d     sheet protected, then freed ;
'@d   - loading a map on a protected sheet raises (Series.HasLeaderLines) : the chart object model is
'@d     unreachable there. Hence a freeing that operates on the sheet and not on the map.
'@d   Accepted price : without the add-in a recipient can no longer paste the map elsewhere - they see
'@d   it, print it, export it to PDF.
'@d
'@d VERIFYING, IN PURE VBA
'@d   RSA-2048 / SHA-256 / PKCS#1 v1.5 in fmodCryptoFunctions : no reference, no CNG, Mac-compatible.
'@d   The module only verifies - why signing cannot happen here, and the whole issuing chain, are in
'@d   'workflow' 7.6. Three design decisions worth keeping :
'@d     - Montgomery reduction rather than reduction by division, not for speed but for correctness :
'@d       REDC needs no division of large numbers, which is where hand-written arithmetic breaks, and
'@d       entering the domain is done by doublings, which need none either ;
'@d     - limbs of 15 bits : a product is then at most 2^30, and a column of 137 stays under 2^53, the
'@d       mantissa of the Double that stands in for the LongLong 32-bit Office lacks ;
'@d     - the licence code is an ASCII token, b64(payload) "." b64(signature). The signed payload is
'@d       UTF-8, but a code pasted into a form arrives as a VBA string where an accented character is
'@d       no longer its two bytes, and the signature covers bytes.
'@d   >VerifyAndParse returns False and fills LastError ; it never raises. That is a deliberate
'@d   departure from the fail-loud rule (see 4.05) : the user has just typed something, and a bad code
'@d   is a user event, not a broken contract. The broken contracts are elsewhere - the setters above,
'@d   and >LabelKeyOfType on an enum member it does not cover.
'@d
'@d THE KEY AND THE NOTICE
'@d   - the public key in mxMapsLicence goes with one private key : replacing it invalidates every licence
'@d     already issued ('workflow' 7.6) ;
'@d   - the notice of a protected map (mxMapsSheets>AddMapDisclaimer) is an English literal outside
'@d     Localized_Strings : the recipient of a map file may not share the author's language.


'----------------------------------------------------------
'
' Workflows
'
'----------------------------------------------------------


'@w#0. Reading these workflows / 0.1 The notation
'@w   A workflow section lists entry points, and an entry point alone does not say how it
'@w   relates to the next one. So every section with more than one opens on a line that says
'@w   what binds them, and what enforces it.
'@w
'@w > n. an entry numbered is a step of a sequence, walked in that order
'@w > an entry not numbered is reachable on its own : a command available at any time, one of
'@w   several ways into the same place, or one of several cases of the same event
'@w
'@w   Inside an entry, the tree reads :
'@w   |--> a call the step makes, in order
'@w   |==> the decisive call - the one the step exists for
'@w   `--> the last call of that level
'@w   N.B. a trap, an invariant, or a decision and its date
'@w   (see 'conception' x.xx) the topic that says what the object is ; a workflow says what
'@w   happens to it, never what it is
'@w
'@w   N.B. an order can be enforced or merely usual, and the two are not the same thing to a
'@w        reader who is debugging. 3.1 and 5.2 are enforced - the ribbon enables the next button
'@w        from the flags or the mark the step set. A section that says "in order" says which of
'@w        the two it means.
'@w


'@w#1. Add-in / 1.1 Opening sequence
'@w   Four entries, none of them a step. Three are events Excel raises at startup, and their
'@w   order depends on whether a workbook opens with it - the N.B. at the end of the section
'@w   says which way. The fourth, mxMaps>SetActiveMap, is not an entry at all : it is the
'@w   routine the events share, written out once instead of twice.
'@w
'@w Events are triggered at Excel opening
'@w
'@w > ThisWorkbook>Workbook_Open
'@w   |
'@w   |--> ThisWorkbook>OtherRunningInstance : another MapeXlsm already open in this Excel ? Application.AddIns2
'@w   |    |     also lists the add-ins opened by hand ; each one resolves by Workbooks(name) - a closed one or
'@w   |    |     an XLL does not - and a MapeXlsm is recognized by its MapeXlsmVersion stamp. Nothing is
'@w   |    |     stored : what is open is looked at (see 'conception' 2.10)
'@w   |    `--> ThisWorkbook>RefuseSecondInstance : one found - a standalone mxMapsLocalizer (the model does
'@w   |          not exist yet ; the Office interface language, else 1033 - no saved setting is read), a
'@w   |          message naming both files, then ThisWorkbook.Close : the second one closes itself before
'@w   |          building anything. The first opened wins
'@w   |--> ThisWorkbook>CheckTrustAccess : dev build only (ThisWorkbook>IsDevBuild, a stamped property, never
'@w   |     probed) - warns when the VBA project is not trusted
'@w   |--> New mxAppEventsManager : turns on the application events manager
'@w   |--> New mxMaps : initializes ThisWorkbook>Maps - the services are created (mxMapsInstallation among
'@w   |     them, passive), no library is opened. No ThisWorkbook.Maps read may happen during this New : the
'@w   |     field is assigned when it returns
'@w   |--> ThisWorkbook>InitMapsLanguage : sets the UI language on MapsLocalizer through
'@w   |    |     ThisWorkbook>InterfaceLanguage (saved setting, else the Office UI language, else 1033 ; not
'@w   |    |     persisted here - the ribbon language pick is the only save)
'@w   |    `--> mxMapsLibraries>ReadUserSetting (LANGUAGEID) : read closed from the default user library
'@w   |          (ReadCell, bAllowOpen:=False) - never opens it, never creates it (see 'conception' 2.09)
'@w   `==> mxMapsInstallation>CheckAtStartup : after the language, the message being localized - silent when
'@w         the three shipped files are sound, one message otherwise ; warns, never blocks (see 'workflow' 1.4)
'@w
'@w > mxAppEventsManager>coAppEvent_WorkbookActivate
'@w   N.B. : runs only after mmodCustomRibbon>RCbRibbonOnLoad when no workbook opens at Excel startup
'@w   |
'@w   |--> mxMaps>GuardSheetSwitch (workbook level) : a switch by code goes on ; a running operation or
'@w   |     open windows let the user go on or send the user back - and the handler stops there (see
'@w   |     'conception' 3.10)
'@w   |--> mxMapsLibraries>WarnShippedLibraryShown : a shipped library the user has just shown is read-only,
'@w   |     said once - and not when the add-in shows it to copy a sheet out of it
'@w   |--> mxMaps>SetWorkbookMapsProtection : the maps of that workbook unprotected
'@w   |--> mxMaps>LeaveActiveMap : the active map of the workbook left is left properly - attributes saved,
'@w   |     watch stopped (a workbook switch runs no SheetDeactivate)
'@w   `--> mxMapsSheets>IsAMapSheet / >IsAProcessedMapSourceSheet / >IsAMapSourceSheet : the sheet type
'@w         |--> map sheet : mxMaps>SetActiveMap, unless MapDrawingInProgress ; DisplayMapeXlsmTab
'@w         |--> source sheet : mxMaps>LeaveActiveMap ; DisplayMapeXlsmTab
'@w         `--> other sheet : mxMaps>LeaveActiveMap when a map was active ; DisplayMapeXlsmTab in every
'@w               case - no SheetActivate follows a workbook switch, and a library shown or hidden
'@w               changes the groups on view
'@w
'@w > mxMaps>SetActiveMap
'@w   |
'@w   |--> mxMaps>PreviousSheetName = ActiveSheet.Name
'@w   |--> mxMapsSheets>IsATemplateSheet : skips inert template sheets (ActiveMap = Nothing, exit)
'@w   |==> mxMaps>ActiveMap = mxMaps>LoadMap(ActiveSheet) : Nothing when no backup yet, exit (see 'workflow' 6.4)
'@w   |--> mxMaps>RestoreSelectionPane (see 'conception' 3.09)
'@w   |--> Application>ShowChartTipNames / .ShowChartTipValues = False : disables chart screentips
'@w   |--> mxMapShapesEventsWatch>StartWatching ActiveMap>MapSheet : starts shape events monitoring
'@w   `--> mxMaps>CheckDataSheetAgainstMap : the data sheet changed since the map read it ? Said, and the
'@w         update offered - asked again only when the sheet changes again (see 'conception' 1.12)
'@w
'@w > mmodCustomRibbon>RCbRibbonOnLoad
'@w   (= callback of customUI>onLoad)
'@w   |
'@w   |--> New mxMaps : initializes ThisWorkbook>Maps if necessary
'@w   |--> mmodCustomRibbon>RibbonPointerSave : ObjPtr of the IRibbonUI kept in a variable of the Excel process
'@w   |     environment named after the add-in file - it survives a VBA reset, dies with Excel, is written into
'@w   |     no file (see 'conception' 4.07)
'@w   |--> mxMaps>SetWorkbookMapsProtection : the maps of the active workbook unprotected - the add-in may be turned
'@w   |     on after that workbook was opened, and no WorkbookActivate ran
'@w   `--> mmodCustomRibbon>DisplayMapeXlsmTab : displays the MapeXlsm tab ; on a map sheet, mxMaps>SetActiveMap
'@w         first when no map is active (same case)
'@w   N.B. on a library sheet the tab stays : its ActiveWorkbook-based groups hide and grLibrary leads back
'@w        (mmodCustomRibbon>IsLibrarySheetActive, see 'conception' 2.09).
'@w   N.B. after a VBA reset, mmodCustomRibbon>RibbonPointerLoad rebuilds moRibbon from that variable (CopyMemory,
'@w        Windows only) before DisplayMapeXlsmTab, HideMapeXlsmTab or RCbGetVisible use it.


'@w#1. Add-in / 1.2 Closing sequence
'@w   Two cases, never both : the add-in closing, or a user workbook closing while the add-in
'@w   stays - the second entry exits at once when it is the add-in itself. What they share is
'@w   the translation-matrix guard ('workflow' 4.3), which is why it is written in neither.
'@w
'@w > ThisWorkbook>Workbook_AddinUninstall : the add-in unticked in the Add-ins dialog - noted
'@w   (cbIsUninstalling) for the event below, which follows it
'@w
'@w > ThisWorkbook>Workbook_BeforeClose
'@w   (the add-in closes : end of the Excel session, unloaded from the Add-ins dialog, or closed by code)
'@w   |
'@w   |--> ThisWorkbook>Maps Is Nothing : after a VBA reset the model is gone - everything below is skipped,
'@w   |     the closing of the libraries included : only mmodCustomRibbon>RibbonPointerForget runs
'@w   |--> mxMapsTranslationAuthoring>GuardTranslationMatrixOnClose : a translation matrix still being edited
'@w   |    |     (>PendingTranslationMatrixName : mxMaps>MatrixBeingEditedCopyCodeName, the draft) ; none :
'@w   |    |     nothing happens. When the add-in itself closes, the question is asked whatever workbook
'@w   |    |     holds the editing copy
'@w   |    |==> mxMapsTranslationAuthoring>ImportTranslationMatrixToAddIn : Yes, once the draft passes
'@w   |    |     >ControlTranslationMatrix - the copy is written into the matrix, in its library, and that
'@w   |    |     library is saved (see 'workflow' 4.3)
'@w   |    |==> mxMapsTranslationAuthoring>DiscardTranslationMatrix : No - the editing copy is discarded
'@w   |    |     (see 'workflow' 4.3)
'@w   |    `--> Cancel = True : Cancel was answered, or a matrix is still pending after the answer
'@w   |--> Cancel = True : Workbook_BeforeClose returns at once - the close is cancelled ; the model, the open
'@w   |     libraries and the ribbon pointer are all left standing, and the add-in stays usable
'@w   |--> Set cpAppEvtMngr = Nothing : application events watch ThisWorkbook>AppEvtMngr is released
'@w   |--> mxMaps>ProtectOpenWorkbooks : only when the add-in was unticked - in each open workbook, the active map
'@w   |     left (attributes written), then every map sheet protected with its credits notice ; a workbook
'@w   |     without unsaved change keeps its Saved state
'@w   |--> mxMaps>ShutDown : the teardown ; a failure is displayed, never raised - Excel must be able to close
'@w   |    |--> mxMaps>MatrixBeingEditedWorkbook / >MatrixBeingEditedCopyWorkbook = Nothing : no reference
'@w   |    |     kept on a library about to close, nor on the workbook of a draft
'@w   |    |--> mxMapsLibraries>CloseLibraries : closes the libraries of the discovered list
'@w   |    |    |--> ciLibraries.Count = 0 : nothing was discovered in this session, nothing is closed
'@w   |    |    |--> Application.EnableEvents : saved, turned off for the loop - closing a workbook fires the
'@w   |    |    |     application events exactly like opening one - and put back as it was, error exit included
'@w   |    |    `--> mxMapsLibrary>CloseLibrary : for each discovered library
'@w   |    |         |--> mxMapsLibrary>IsOpen : already closed - skipped, never opened just to be closed
'@w   |    |         |--> Workbook.Save : only when the library changed and is not read-only
'@w   |    |         `--> Workbook.Close SaveChanges:=False : closed without a prompt
'@w   |    `--> mxMaps>Clear : releases the model
'@w   |         |--> mxMaps>ActiveMap = Nothing : the setter stops the outgoing map's shape watcher ; the
'@w   |         |     attributes table is not saved here (mxMaps>UnSetActiveMap does that)
'@w   |         |--> mxMaps>TestingMap = Nothing : the setter releases the authoring scratch map (mxMap>ReleaseMap)
'@w   |         |--> mxMap>ReleaseMap : for each map of the collection - shape watcher unhooked
'@w   |         |     (>ReleaseWatching), containers emptied, Parent / ParentMap links severed, references
'@w   |         |     nulled : VBA counts references and collects no cycle, so a map left linked would stay in
'@w   |         |     memory with all its shapes until Excel exits
'@w   |         `--> ciMaps = New Collection
'@w   |--> ThisWorkbook>Maps = Nothing : the add-in drops its reference to the model
'@w   `--> mmodCustomRibbon>RibbonPointerForget : outside the Maps guard, so it runs after a VBA reset too.
'@w         |     The add-in may be reopened in the same Excel, and app events may run RibbonPointerLoad
'@w         |     before the new onLoad : the variable must not still hold the released IRibbonUI.
'@w         |     A failure is displayed, never raised
'@w         `--> mmodCustomRibbon>RibbonPointerSave "" : SetEnvironmentVariableW with a null value removes
'@w               MAPEXLSM_RIBBONPOINTER_<add-in file name> (Windows only ; nothing is kept on Mac)
'@w   N.B. the add-in is not saved on close, deliberately. A save is refused in the User build :
'@w        ThisWorkbook>Workbook_BeforeSave cancels it and says so (>ExplainRefusedSave), unless
'@w        ThisWorkbook>IsSavable, which derives from the build stamp (ThisWorkbook>IsDevBuild). Excel offers
'@w        to save an add-in whose code has changed : in the User build, Workbook_BeforeClose ends by setting
'@w        Saved, so the question is not asked and a changed code is lost.
'@w        See 'conception' 2.10.
'@w   N.B. on the User build installed in AddIns\MapeXlsm : unloading the add-in from
'@w        the Add-ins dialog closes the libraries with it, and reloading it in the same Excel neither crashes
'@w        nor meets the single-instance guard ; two VBA resets in a row, each followed by a ribbon action,
'@w        leave the ribbon working (the pointer rebuilt by CopyMemory without AddRef did not fail).
'@w   N.B. a library opened through an instance outside the discovered list (mxMapsLibraries>SheetByFullKey,
'@w        >DefaultUserLibrary) is closed only when that list is not empty and holds its path :
'@w        mxMapsLibrary>CloseLibrary finds the workbook by its full path.
'@w
'@w > mxAppEventsManager>coAppEvent_WorkbookBeforeClose : exits at once for the add-in itself - at the end of
'@w   a session there is nothing to prompt nor to purge. The order between this event and
'@w   ThisWorkbook>Workbook_BeforeClose is not relied upon : mxMaps>ShutDown orders the teardown itself.
'@w   A user workbook closing : 'workflow' 6.9 ; a shipped library the user had shown : 'workflow' 2.5.

'@w#1. Add-in / 1.3 Changing the interface language
'@w > mmodCustomRibbon>RCbMxLanguage
'@w   (the "interface" language dropdown)
'@w   |
'@w   |--> mxMapsLibraries>SaveUserSetting (LANGUAGEID) : the ribbon pick is the only place where the interface
'@w   |    |     language is persisted (read at opening by ThisWorkbook>InitMapsLanguage, 'workflow' 1.1)
'@w   |    |==> mxMapsLibraries>DefaultUserLibrary : the default user library, minted when absent (see 'workflow' 2.1)
'@w   |    `--> MxLibTech.Cells(peOBJ_MXTPES_LIBSTNG_LANGUAGEID, 1) = the code ; mxMapsLibrary>SaveLibrary (a
'@w   |          read-only library raises) - the library stays open hidden until the libraries close
'@w   |--> mxMapsLocalizer>Language = the picked code : GetText answers in that language from now on
'@w   |--> mxMapsSourcesSearch>Invalidate : the catalogue index holds localized map labels, it is rebuilt at
'@w   |     its next use (see 'conception' 1.026)
'@w   `--> mmodCustomRibbon>InvalidateRibbon : every getLabel callback replays in the new language
'@w   N.B. a pick mints the default user library when it is absent - so do a folder
'@w        added, the library opened from the menu and an import into it ; reading the setting at
'@w        opening never writes anything.
'@w   N.B. forms localize themselves when activated (mxMapsLocalizer>LocalizeForm). The language of the
'@w        labels drawn on a map is another axis : 'workflow' 6.7.


'@w#1. Add-in / 1.4 Checking the installation
'@w   Two entries, one judgement : at every start, silently unless something is wrong, and on demand
'@w   from the ribbon, which always answers and also hashes the two shipped libraries.
'@w   mxMapsInstallation reads nothing itself : it runs a discovery and judges its findings (see
'@w   'conception' 2.10).
'@w
'@w > mxMapsInstallation>CheckAtStartup
'@w   (from ThisWorkbook>Workbook_Open, after InitMapsLanguage - see 'workflow' 1.1)
'@w   |
'@w   |==> mxMapsInstallation>RunDiscovery : mxMapsLibraries>Refresh (see 'workflow' 2.1). A duplicate makes
'@w   |     the discovery raise by contract : LIBREFERENCEDUPLICATE / LIBPRODUCTDUPLICATE are caught by their
'@w   |     number and reported from the findings ; any other error is relayed untouched
'@w   |--> mxMapsInstallation>InstallationProblems : mxMapsInstallation>RoleProblem for PRODUCT, then REFERENCE
'@w   |    |--> mxMapsLibraries>LibrariesOfRole : more than one - several copies, their paths listed
'@w   |    |--> none : why, from mxMapsLibraries>ExpectedFileName - the file present among UnmarkedFiles or
'@w   |    |     UnknownRoleFiles (damaged or replaced), present as a library of another role (replaced), or
'@w   |    |     absent from every folder searched (not found, SearchedFolders listed)
'@w   |    `--> one : its mxMapsLibrary>ReleaseVersion against ThisWorkbook>MapeXlsmVersion - User build only,
'@w   |          a dev's libraries move between builds ; in the dev build, its folder against
'@w   |          mxMapsLibraries>DevLibrariesFolder
'@w   `--> MsgBox : nothing when all is sound ; else one message - the problems, then the remedy
'@w         (mxMapsInstallation>Remedy) : in the User build, extract the whole zip of the installed version
'@w         again into ThisWorkbook.Path ; in the dev build, the libraries\ folder of the repository
'@w
'@w > mmodCustomRibbon>RCbCheckInstallation
'@w   (the "Check installation" button of the ribbon, group "About")
'@w   |
'@w   `--> mxMapsInstallation>VerifyInstallation : always answers
'@w         |--> mxMapsInstallation>RunDiscovery ; >InstallationProblems : as at startup ; a problem is
'@w         |     reported, and nothing is hashed
'@w         |--> mxMapsInstallation>StampedValue : no hash stamped in this add-in (built before the stamps) :
'@w         |     said, and nothing more
'@w         |--> mxMaps>ShowOperationMessage : the wait window, while
'@w         |    `--> mxMapsInstallation>HashProblem : per library - fmodFilesFunctions>ReadFileBytes (shared),
'@w         |          fmodCryptoFunctions>fmodCrypto_Sha256Hex (pure VBA), compared without case to the hash
'@w         |          xdevBuildAddIn>StampBuild wrote into the add-in (see 'workflow' 7.1)
'@w         `--> mxMaps>CloseOperationMessage ; MsgBox : "sound", or the problems and the remedy
'@w   N.B. the hashes hold only while nothing rewrites the shipped libraries on the user's machine : they
'@w        open read-only in the User build (see 'workflow' 2.3).


'@w#2. Libraries / 2.1 Discovering the libraries
'@w   One mechanism, two ways in : Refresh discovers explicitly, and any request that needs
'@w   the list discovers it on the spot. The second entry is the bootstrap, and it is what
'@w   makes the first one optional rather than mandatory.
'@w
'@w > mxMapsLibraries>Refresh
'@w   (explicit ; otherwise the first request that needs the list discovers it : Item, LibraryByRole, SheetByCodeName, OpenLibraries, LibrariesVisible, SaveAllLibraries)
'@w   |
'@w   |--> mxMapsLibraries>Discover : the list emptied, then rebuilt ; a nested call (a ribbon callback
'@w   |    |     during an open) returns at once - cbDiscovering, reset on both exits
'@w   |    |--> mxMapsLibraries>RegisteredFolders : the add-in's own folder, the one of the default user library
'@w   |    |     (>BootstrapUserFolder),
'@w   |    |     in the dev build the libraries\ folder of the repository (>DevLibrariesFolder),
'@w   |    |     then the folders the user registered - one closed read of the default user library's marker
'@w   |    |     sheet (mxMapsLibrary>ReadRange) ; duplicates dropped (AddFolderOnce) ; each kept in SearchedFolders
'@w   |    |--> Dir$ : the "MapeXlsm_*.xlsx" candidates of each folder
'@w   |    |==> mxMapsLibrary>InitFromFile : reads the whole marker (UID, role, schema, release version) in one
'@w   |    |     read, without opening the file (see 'workflow' 2.3) ; no UID : not a library, kept in
'@w   |    |     UnmarkedFiles ; a role it cannot read : kept in UnknownRoleFiles, never counted as USER
'@w   |    |--> the findings, filled before any guard raises : SearchedFolders, UnmarkedFiles,
'@w   |    |     UnknownRoleFiles and the libraries per role (mxMapsLibraries>LibrariesOfRole) - what
'@w   |    |     mxMapsInstallation judges (see 'workflow' 1.4)
'@w   |    |--> two REFERENCE libraries raise LIBREFERENCEDUPLICATE, two PRODUCT ones LIBPRODUCTDUPLICATE :
'@w   |    |     a second one would be shadowed without a word, and a second PRODUCT would capture the product
'@w   |    |     imports. The list stays empty, so every request raises again until the copy is gone
'@w   |    `--> ciLibraries.Add : USER libraries first, then PRODUCT, then REFERENCE - the resolution order
'@w   `--> mxMapsSourcesSearch>Invalidate : the catalogue indexes what the libraries hold (see 'conception' 1.026)
'@w
'@w > mxMapsLibraries>DefaultUserLibrary / >LibraryByRole
'@w   (bootstrap)
'@w   |
'@w   |--> mxMapsLibraries>BootstrapUserFolder : %APPDATA%\MapeXlsm in the User build, the add-in's own folder in
'@w   |     the dev build - the library holding the registry and the user settings cannot be found through them
'@w   |--> mxMapsLibraries>CreateLibrary : the default USER library created when absent, its folder too
'@w   |    |--> Workbooks.Add ; a marker sheet ; SaveAs .xlsx - never over an existing file : a file already
'@w   |    |     there without a marker raises
'@w   |    |--> mxMapsLibrary>Stamp : mints the UID once, writes role and schema, hides the marker
'@w   |    `--> mxMapsLibrary>SaveLibrary ; mxMapsLibraries>Refresh
'@w   `--> mxMapsLibraries>LibraryByRole (PRODUCT) : never minted - Nothing, and the caller refuses with an
'@w        informed message ('workflow' 3.2)
'@w   N.B. the list is a session cache : after any file manipulation on disk, mxMapsLibraries>Refresh.
'@w   N.B. several USER libraries may coexist, under any "MapeXlsm_*.xlsx" name marked USER ; only the
'@w        default one has a fixed name. Every write of the USER role goes to that default library,
'@w        MapeXlsm_MySources.xlsx, where the user settings live too (mxMapsLibraries>WriteTargetLibrary) ;
'@w        the others are read, and edited by hand. mxMapsLibraries>LibraryByRole, which answers the first
'@w        of the list in folder then Dir$ order, serves reads only.


'@w#2. Libraries / 2.2 Registering a libraries folder
'@w > mmodCustomRibbon>RCbAddLibraryFolder
'@w   (ribbon, group grLibrary "Libraries handling", menu Libraries > Add a folder...)
'@w   |
'@w   |--> mmodCustomRibbon>PickLibraryFolder : the Office folder picker, opened on the user library's
'@w   |     folder ; cancelled : nothing happens
'@w   |--> mxMaps>CloseUFormsBeforeLeaving : the windows open on the current sheet, closed with the user's
'@w   |     leave - a library may be shown next (see 'conception' 3.10)
'@w   |--> mxMapsLibraries>AddRegisteredFolder
'@w   |    |--> Dir$ : trailing separator normalized ; a folder that does not exist raises
'@w   |    |--> mxMapsLibraries>RegisteredFolders : already registered (compared without case) : False
'@w   |    |--> mxMapsLibraries>ShippedConflictsIn : the folder read like Discover (prefix, marker), its
'@w   |    |     PRODUCT / REFERENCE libraries counted against those already known - a second copy of a
'@w   |    |     shipped library : False, its paths returned in sConflicts, nothing written
'@w   |    |==> mxMapsLibraries>DefaultUserLibrary : the folder written in the first free row of its marker
'@w   |    |     sheet, the library opened for writing ; a full registry raises (see 'workflow' 2.3)
'@w   |    `==> mxMapsLibrary>SaveLibrary ; mxMapsLibraries>Refresh (see 'workflow' 2.1)
'@w   `--> MsgBox "folder added", "folder already known", or the conflict naming the files - another folder
'@w         is picked with a second click
'@w   N.B. the registry lives in the user library, not in the add-in : it survives an add-in replacement.
'@w
'@w > mmodCustomRibbon>RCbRemoveLibraryFolderContent
'@w   (menu Libraries > Remove a folder : a dynamic submenu, rebuilt at every drop)
'@w   |
'@w   |--> mxMapsLibraries>UserRegisteredFolders : the folders the user registered, never the add-in's own -
'@w   |     one item each, the id a prefix and an index, the path in the tag (escaped by CreateAttribute)
'@w   `--> none : one disabled item, "No folder registered"
'@w
'@w > mmodCustomRibbon>RCbRemoveLibraryFolder
'@w   (an item of that submenu)
'@w   |
'@w   `--> mxMapsLibraries>RemoveRegisteredFolder (control.Tag)
'@w        |--> mxMapsLibrary>InitFromFile : the default user library, no discovery run - it also works on an
'@w        |     installation the discovery raises on : that is the way out of a folder holding a second
'@w        |     shipped library
'@w        |--> every entry of that folder cleared (compared without case) ; the gaps left are harmless, the
'@w        |     registry being read blanks dropped (mxMapsLibraries>RegistryEntries)
'@w        `==> mxMapsLibrary>SaveLibrary ; mxMapsLibraries>Refresh (see 'workflow' 2.1)
'@w   N.B. removing is forgetting where to look : the files are never moved nor deleted.


'@w#2. Libraries / 2.3 Reaching a library : reading closed, opening hidden
'@w   Three ways in, in order of cost : read a closed file, open it hidden, or resolve across
'@w   the ones already open. The cheapest that answers is the one to use, and the first exists
'@w   precisely so that probing a candidate never opens anything - opening one fires the
'@w   application events, which probe the candidates again.
'@w
'@w > mxMapsLibrary>ReadCell / >ReadRange
'@w   (reading a library without opening it - the marker of a candidate file (mxMapsLibrary>InitFromFile),
'@w   the folder registry (mxMapsLibraries>RegisteredFolders, 'workflow' 2.1) and the user settings
'@w   (mxMapsLibraries>ReadUserSetting, see 'conception' 2.09))
'@w   |
'@w   |--> Application.Workbooks : the library is already open (matched on its full path) - its cells are
'@w   |     read directly, a missing sheet reading as empty
'@w   |--> Dir$ : the file is not on disk - the read answers empty and raises nothing : probing a file that
'@w   |     turns out not to be a library is the normal case
'@w   `--> Application.ExecuteExcel4Macro : the library is closed - an external reference is evaluated,
'@w        |     'folder[file]sheet'!RxCy, which opens nothing (the apostrophes of the path are doubled)
'@w        |--> ReadCell : one cell. A closed empty cell answers 0, so 0 counts as "nothing read" - a
'@w        |    |     genuine 0 included
'@w        |    `--> Workbooks.Open (ReadOnly) : only when nothing was read and bAllowOpen is True - events
'@w        |          and screen updating off, read, close. No caller allows it : ReadRange and
'@w        |          ReadUserSetting both pass bAllowOpen False, and get Empty instead
'@w        `--> ReadRange : the whole column slice in one call, a TEXTJOIN joined by "|" ; bIgnoreEmpty
'@w             |     drops the blanks (a list : the registry) or keeps their place (a fixed layout : the marker)
'@w             |--> mxMapsLibrary>OpenedRange : when the Excel 4.0 call itself fails - refused by a policy or
'@w             |    |     an antivirus, or a path the external reference cannot express (a bracket in a folder
'@w             |    |     name). An empty cell or a missing sheet is no failure : they answer a value or an
'@w             |    |     error value. Workbooks.Open read-only, events and screen updating off, read through
'@w             |    |     mxMapsLibrary>RangeOfWorkbook, closed at once - a user library kept open read-only
'@w             |    |     could not be written afterwards
'@w             |    `--> cbDEBUG_FORCEOPENFALLBACK : test switch, False in every build - the refusal cannot be
'@w             |          caused on a dev machine
'@w             `--> mxMapsLibrary>ReadCell (bAllowOpen False), row by row : when TEXTJOIN answered an error
'@w                   value - Excel older than 2019 - still without opening
'@w   N.B. why a read opens only in that last resort, events off : opening a workbook fires
'@w        WorkbookActivate, whose handler asks for the map sources, which read the candidate files again -
'@w        an endless loop.
'@w   N.B. the Trust Center box "Enable Excel 4.0 macros when VBA macros are enabled",
'@w        unticked (its default), does not refuse ExecuteExcel4Macro on a closed external reference - it
'@w        blocks running XLM macros only. What would refuse it (a policy, an antivirus hooked on AMSI, Mac)
'@w        is not known : the opening fallback covers it.

'@w
'@w > mxMapsLibrary>Workbook(Get)
'@w   (the workbook of a library, opened on demand : every sheet request of a library goes through it -
'@w   mxMapsLibrary>SheetByCodeName, >SheetByName, >SheetsOfType, >Stamp, and >Visible when showing)
'@w   |
'@w   |--> Application>Workbooks : the library is already open - matched on its full path, never on its
'@w   |     file name (two libraries in different folders may share one) - and returned as is
'@w   |--> Dir$ : the file is no longer on disk - the property returns Nothing and raises nothing. The
'@w   |     caller decides : a reader answers as if the library were empty (no sheet, empty collection),
'@w   |     a writer raises its own error (mxMapsLibraries>MoveSheetToLibrary : LIBFILENOTFOUND,
'@w   |     "The library file cannot be reached")
'@w   `--> Workbooks.Open : the file is opened, then hidden - read-only for the two shipped libraries in the
'@w        |     User build (mxMapsLibrary>OpensReadOnly : PRODUCT or REFERENCE, and not ThisWorkbook>IsDevBuild) :
'@w        |     nothing may rewrite them on the user's machine, the hashes of 'workflow' 1.4 rely on it
'@w        |--> Application>ScreenUpdating / .EnableEvents : both saved on entry, turned off for the open,
'@w        |     put back as they were on exit, the error exit included. Events are cut because opening a
'@w        |     workbook fires WorkbookActivate, whose handler asks for the map sources, which lead back
'@w        |     here ; they are restored, never forced to True, since the caller may have cut them itself
'@w        |--> Workbook.Windows(1).Visible = False : the library stays out of sight
'@w        `--> Workbook.Saved = True : hiding the window flags the workbook as modified ; nothing was
'@w              changed, so the flag is put back
'@w   N.B. an opened library stays open, hidden, until the libraries are closed at add-in shutdown
'@w        (mxMaps>ShutDown, 'workflow' 1.2).
'@w   N.B. mxMapsLibraries>SaveAllLibraries skips a library opened read-only by design (OpensReadOnly) ; any
'@w        other read-only one still raises in mxMapsLibrary>SaveLibrary - a lost write is never silent.
'@w   N.B. Workbook opens whatever it is asked for. A path that must never open a file tests
'@w        mxMapsLibrary>IsOpen first : mxMapsLibraries>LibraryOfSheet, >OpenLibraries (bOpenIfNeeded False),
'@w        mxMapsLibrary>SaveLibrary, >CloseLibrary, >IsWritable, >Visible (reading, or hiding). A ribbon
'@w        callback that reaches Workbook on a closed library would reopen it while it is being closed
'@w        (mxMapsLocalizer>GetSourceAvailableLanguages, behind >GetMapAvailableLanguages, is guarded for it).
'@w
'@w > mxMapsLibraries
'@w   (resolving a sheet across the libraries)
'@w   |
'@w   |--> mxMapsLibraries>SheetByCodeName : the first match, USER, then PRODUCT, then REFERENCE, opening them
'@w   |     as it goes ; >RequiredSheetByCodeName raises when the sheet is nowhere
'@w   |--> mxMapsLibraries>SheetByKey (UID, codename) : that library only (>LibraryByUID)
'@w   `--> mxMapsLibraries>SheetByFullKey (UID, folder, file, codename) : the exact file first
'@w        (mxMapsLibrary>InitFromFile) when it still carries the UID ; else SheetByKey (the library moved
'@w        or was renamed) ; no UID : SheetByCodeName (maps older than the composite key)


'@w#2. Libraries / 2.4 Resolving the source of a map at load
'@w   Two moments of one load, not two commands : the resolution happens inside mxMaps>LoadMap,
'@w   the notification after it, once the progress bar is gone. Nothing warns the user while
'@w   the load is running.
'@w
'@w > mxMapBackupSheet>LoadSettingsMapSourceSettings
'@w   (from mxMaps>LoadMap, 'workflow' 6.4)
'@w   |
'@w   |--> mxMap>SetStoredSourceIdentity : the stored identity read from the backup (source codename,
'@w   |     library UID, folder and file), kept for comparison
'@w   |==> mxMapsLibraries>SheetByFullKey ; not found : mxMapSourceSheet>SourceSheet (SheetByKey when a UID
'@w   |     is known, else codename then tab name) - tolerant, the source may be gone (see 'workflow' 2.3)
'@w   |--> mxMapSourceSheet>SetSourceSheetIdentity : binds the map's wrapper on the sheet actually found -
'@w   |     caches erased first, then UID, codename and name derived from the sheet itself
'@w   |--> mxMapSourceSheet>LoadMapSourceSettingsArray : source reachable, its settings loaded ; default
'@w   |     label, language and static groups (GetSettingsMapLabel / GetSettingsMapLanguage /
'@w   |     GetSettingsGroupsAreStatic)
'@w   `--> the map settings from the backup : label, padded ID length (mxMapIDsHandler>DefineIDLengths),
'@w        projection and geocoding bounds, translation sheet, credits
'@w
'@w > mxMaps>NotifyStaleSourceIdentity
'@w   (end of mxMaps>LoadMap, once the progress bar is gone)
'@w   |
'@w   |--> mxMap>SourceIdentityIsStale : the library was not found where the backup says - never said of the
'@w   |     shipped library, the same for everyone wherever it is installed
'@w   |--> MsgBox : asks whether to refresh the stored identity, naming the workbook the source was found in
'@w   `--> mxMapBackupSheet>SaveSourceIdentity : on Yes ; the map's workbook saved when it has a path
'@w   N.B. a stored UID is a constraint : not found means not found, never the first homonym (see 'conception' 2.06).


'@w#2. Libraries / 2.5 Editing a library by hand
'@w   One command to show, one group to come back. The first entries open a user library. While one
'@w   of its sheets is active, the ribbon keeps only what cannot misfire and grLibrary offers to hide
'@w   or save it.
'@w   Then the dev-build switch, and how what was edited gets written back. The last two concern the
'@w   shipped libraries, which a user of the User build may show through View > Unhide : warned once,
'@w   closed without saving.
'@w
'@w > mmodCustomRibbon>RCbOpenLibraryContent
'@w   (ribbon, menu Libraries > Open a library : a dynamic submenu, rebuilt at every drop)
'@w   |
'@w   |--> mxMapsLibraries>Count discovers an empty list ; >Refresh runs again when it stays empty -
'@w   |     the items come from the findings
'@w   |--> mxMapsLibraries>LibrariesOfRole : one item per user library found, labelled "file (folder)",
'@w   |     the full path in the tag ; the shipped libraries are never offered, they are read-only
'@w   `--> none found : one item for the default user library, empty tag - it is minted when opened
'@w
'@w > mmodCustomRibbon>RCbOpenLibrary
'@w   (an item of that submenu)
'@w   |
'@w   |--> mxMapsLibraries>ShowLibraryForEditing (control.Tag), under a mxMapsSheetSwitchByCodeHold : the switch
'@w   |    |     is the program's (see 'conception' 3.10)
'@w   |    |==> "" : mxMapsLibraries>DefaultUserLibrary, created when absent (see 'workflow' 2.1)
'@w   |    |--> a path : the USER library carrying it among the findings ; none : raises - an explicit path,
'@w   |    |     never LibraryByRole, which answers the first user library by folder and Dir$ order
'@w   |    |--> mxMapsLibrary>Visible = True : window shown, the Saved flag kept
'@w   |    `--> Workbook.Activate
'@w   `--> MsgBox RBN_CSTRIBBN_MSG_TEXT_LIBRARYEDIT : information message
'@w
'@w > On a library sheet - mmodCustomRibbon>IsLibrarySheetActive (>ActiveSheetLibrary,
'@w   mxMapsLibraries>LibraryOfSheet, which never opens a library to answer)
'@w   |--> the groups working on ActiveWorkbook hide (grNewMapSource, grNewGroupsList, grNewMap,
'@w   |     btHandleGroupsLists ; btHandleMapSources by sheet type only, on source, groups-list,
'@w   |     translation and matrix sheets) ; grLibrary stays, labelled after the role
'@w   |     (>RCbLibraryGetLabel, "(read-only)" when mxMapsLibrary>IsWritable is False) - see 'conception' 2.09
'@w   |--> mmodCustomRibbon>RCbHideLibrary
'@w   |    `--> mxMapsLibraries>HideLibraryAfterEditing : a writable library changed (Workbook.Saved False) -
'@w   |          MsgBox Yes (mxMapsLibrary>SaveLibrary) / No (hidden as is, saved at shutdown by
'@w   |          >CloseLibrary : nothing is discarded) / Cancel ; then mxMapsLibrary>Visible = False, under
'@w   |          its own hold
'@w   `--> mmodCustomRibbon>RCbSaveLibrary (shown only when >IsWritable) : mxMapsLibrary>SaveLibrary
'@w
'@w > mmodCustomRibbon>RCbToggleLibraries
'@w   (dev build only)
'@w   |
'@w   `--> mxMapsLibraries>LibrariesVisible : shows every library, or hides the open ones
'@w
'@w > mxMapsLibrary>SaveLibrary (the library just written, held by the caller) / mxMapsLibraries>SaveAllLibraries (every open one) : after a
'@w   programmatic change ; a read-only library is a loud failure (mxMapsLibrary>SaveLibrary) ; at session end
'@w   mxMapsLibraries>CloseLibraries saves what changed ('workflow' 1.2)
'@w
'@w > mxAppEventsManager>coAppEvent_WorkbookActivate
'@w   (the user shows a shipped library through View > Unhide - the libraries open hidden with events off,
'@w   so the activation of a visible one is always the user's)
'@w   |
'@w   `--> mxMapsLibraries>WarnShippedLibraryShown : User build only (mxMapsLibrary>OpensReadOnly) - once per
'@w         display, a message : read-only, nothing typed into it can be saved, it will close without saving
'@w
'@w > mxAppEventsManager>coAppEvent_WorkbookBeforeClose
'@w   (the user closes a shipped library)
'@w   |
'@w   `--> mxMapsLibraries>GuardShippedLibraryOnClose : Workbook.Saved = True - no prompt, hence no Save As :
'@w         a copy saved beside the add-in would carry the prefix and the marker, a second library of the same
'@w         role that makes the discovery raise. The warning mark is cleared, the rest of the handler skipped ;
'@w         the file is reopened, hidden and as shipped, on the next need (mxMapsLibrary>Workbook)


'@w#3. Map sources / 3.1 Authoring a new map source
'@w   One opening act, then three numbered steps, plus one aside. The numbering here is the
'@w   ribbon's own, because that is what the user reads : creating the sheet is not numbered -
'@w   the message that ends it says "Etape 1 au ruban : importer" - and the three buttons that
'@w   follow carry their step number in their label. What enforces the order is the ribbon, not
'@w   a wizard : each step ends on mmodCustomRibbon>InvalidateRibbon, and the next buttons
'@w   follow the flags the step has set - test drawing is refused while DataTableChecked is
'@w   False. Showing the example source is an aside, available at any time.
'@w   N.B. the user's sequence does not stop here : the ribbon's step 4 is 'workflow' 3.2
'@w        (adding the source to a library) and its step 5 is 'workflow' 4.3 (finalizing the
'@w        translation). Three sections of this file for one sequence on screen.
'@w
'@w > Opening act. Create the sheet - mxMaps>ProcessMapSources
'@w   (mmodCustomRibbon>RCbHandleMapSources ; ufMapeXlsmObjects shown in sources mode, ADDMAPSOURCE chosen)
'@w   |
'@w   |--> ufMapeXlsmObjects : the choice (ChosenAction / ChosenKey) ; it hides, the orchestrator unloads it
'@w   |     (see 'conception' 3.05)
'@w   |--> mxMaps>CloseUFormsBeforeLeaving : the windows open on the sheet left, closed with the user's leave
'@w   `--> mxMaps>AddNewMapSourceSheet
'@w        |--> mxMapsLibraries>CopySheetToActiveWorkbook (mxMapsSheets>TemplateSheet MAPSOURCE) : the copy
'@w        |     landing in the user's workbook under the template's clean name, its codename free in every
'@w        |     library
'@w        |--> mmodCustomRibbon>DisplayMapeXlsmTab
'@w        `--> ufAddNewMapSource>UserForm_Activate / >UserForm_QueryClose : label, description, language
'@w              (the content languages, mxMapsLocalizer>ContentLanguages), dynamic or static groups
'@w              (two option buttons, COptBt_GrpsDyn checked by default), background mode, paper and
'@w              orientation, taxonomy node (picker tree hosted in FrameC_TaxoTrv, PopulateTaxonomySelector) ;
'@w              label and background mode mandatory. The choices are written as settings of the new sheet
'@w              (SetSettingsMapLabel, SetSettingsMapDescription, SetSettingsGroupsAreStatic,
'@w              SetSettingsBackgroundDefaultType...) through a scratch TestingMap wrapper in authoring mode ;
'@w              the tab renamed after the label. The window's X asks first (MBX_USRWARNG_..._ABANDONNEWSOURCE,
'@w              "No" by default) : Yes deletes the sheet just added, No goes back to the form
'@w
'@w > 1. Import a SVG - mmodCustomRibbon>RCbImportSvgToSource
'@w   (or by hand : the import is a convenience, not a passage)
'@w   |
'@w   |--> mxMaps>SourceSheetForNewMap : switched to authoring mode (IsSourceInVisibleWorkbook,
'@w   |     AuthoringSourceCodeName)
'@w   `--> mxMapsSvgImport>ImportSvgInteractive
'@w         |--> ufSvgImportWizard : the SVG files (one per level), the level labels, an optional frame, an
'@w         |     optional mapshaper labels CSV, the georeferencing - set (ufSourceGeoreferencing reads the
'@w         |     "-info") or declined (CmdBtn_NoGRef, "No georeferencing", the same message as an -info
'@w         |     that does not calibrate) : the Import button stays shut until one or the other
'@w         |--> ufSvgImportWizard>CmdBtn_AddSvgs_Click : every picked file checked by
'@w         |     mxMapsSvgImport>CheckSvgFormat - refused (no path id, or editor ids "path1234" >= 10 %
'@w         |     of the ids) : a message, the file not listed ; warned (paths without id, editor ids,
'@w         |     shapes other than paths, transforms it cannot apply, codes at another depth than the
'@w         |     rest of the file) : a message, the file listed
'@w         |--> mxMapsSvgImport>ImportSvgToMapSource : fills the source table, every path where it is
'@w         |     drawn - its own transform and its groups' composed (>PathMatrices, >TransformPath) ;
'@w         |     the group columns stay manual
'@w         `--> mxMapsSvgImport>ApplySvgGeoreferencing when an -info was set (geocoding unticked : flag
'@w               cleared) ; declined : mxMapSourceSheet>SetSettingsGeocodingIsAvailable False
'@w
'@w > at any time. Show a model - mmodCustomRibbon>RCbShowMapSourceExample
'@w   |
'@w   `--> mxMapSourceSheet>ShowMapSourceExample : copies the example source from its library into the
'@w         workbook, as a model
'@w
'@w > 2. Control the data - mmodCustomRibbon>RCbControlMapSource
'@w   (sets DataTableChecked, which is what opens step 3)
'@w   |
'@w   |--> mxMaps>TestingMap = New mxMap
'@w   |--> mxMapSourceSheet>ControlNewMapSourceSheet
'@w   |    |--> mxMapSourceSheet>AuthoringSourceCodeName = the active sheet (authoring mode)
'@w   |    |--> mxMapSourceSheet>SetPaddedIDLength
'@w   |    |--> check 0, mxMapSourceSheet>RawIDsFindings : on the raw columns G / H / K, before anything is
'@w   |    |     derived - a parent naming no sector, a SourceID under two parents, a GroupID wider than the
'@w   |    |     pad. Any finding : ufProgressBar shows them in red, pushed to 100 %, and the control stops
'@w   |    |     ("errors found"). WriteDerivedIDs keeps its own guards, which raise : reaching them is a bug
'@w   |    |--> mxMapSourceSheet>WriteDerivedIDs ; >WriteSourceInventory
'@w   |    |--> only when the source declares no code space :
'@w   |    |    |--> mxMapSourceSheet>UpperCaseCodeSpace : codes in lower case that a list knows in upper case
'@w   |    |    |     ("fr" / "FR") - MsgBox : Yes = >UpperCaseSourceCodes (G and H rewritten) then
'@w   |    |    |     >WriteDerivedIDs again ; No = codes kept, no space declared, ufSourceCodeSpaces skipped.
'@w   |    |    |     Not offered when upper case would merge two codes
'@w   |    |    `--> ufSourceCodeSpaces (modal) : one editable combo per level (>GetSourceLevels), detected
'@w   |    |          spaces first (mxMapsCodeListsSheet>DetectCodeSpaces, a unique best preselected, a tie
'@w   |    |          never) ; Declare writes >SetSettingsLevelCodeSpaces, any other close goes on undeclared
'@w   |    |--> ufProgressBar : 17 steps with static groups, 15 without (checks 11 and 16 are static only) -
'@w   |    |     check 0, the table load, no void, ID lengths, parentedID and groupedID coherence, one group
'@w   |    |     and one label per sector (>SectorsWithSeveralValues : a SourceID met with two values) ... then
'@w   |    |     the declared code spaces against mxMapsCodeSpacesSheet (known, codes within lengths) and,
'@w   |    |     last, every code against the list of its space when it has one (mxMapsCodeListsSheet>
'@w   |    |     CodeStatus : unknown refused, retired reported in orange). The numbering has no 9 nor 10
'@w   |    |--> codes outside their space (checks 17, 18) : after "errors found", a second MsgBox says the ways
'@w   |    |     out (MBX_USRWARNG_..._CODESOUTOFSPACE) - a part of a territory takes its territory's code, a
'@w   |    |     territory without a code leaves the source, or the declaration is emptied
'@w   |    `--> mxMapSourceSheet>DataTableChecked = True only when no check failed
'@w   `--> mmodCustomRibbon>InvalidateRibbon : the next buttons follow the flags
'@w
'@w > 3. Test the drawing - mmodCustomRibbon>RCbTestMapDrawing
'@w   (refused while DataTableChecked is False)
'@w   |
'@w   `--> mxMapSourceSheet>TestMapDrawing
'@w         |--> ThisWorkbook>AppEvtMngr = Nothing ; mxMapShapesEventsWatch>SuspendWatching (the active map)
'@w         |--> mxMapsSheets>SetNewSheet : a very hidden temporary sheet
'@w         |--> mxMapSourceSheet>TestDrawSector -> mxMapShapesDrawer>DrawFreeForm : every parentedID drawn,
'@w         |     under ufProgressBar ; a sector that fails is reported (red line, the drawer's diagnosis) and
'@w         |     the test goes on - the one place where a drawing error does not propagate, by design
'@w         |--> Shapes.SelectAll / Group / Copy, Pictures.Paste : what did draw pasted as a picture on the
'@w         |     source sheet (nothing pasted when nothing drew) ; the temporary sheet deleted
'@w         `--> mxMapShapesEventsWatch>ResumeWatching ; New mxAppEventsManager ;
'@w               all drawn : success message, mxMapSourceSheet>MapDrawingChecked = True ;
'@w               failures : ufProgressBar pushed to 100 % (its X closes it), "incomplete drawing" with the
'@w               count, MapDrawingChecked stays False
'@w   N.B. next step : mxMapSourceSheet>FinalizeMapSource ('workflow' 3.2).


'@w#3. Map sources / 3.2 Finalizing a source into a library
'@w > mmodCustomRibbon>RCbFinalizeMapSource (USER library) / >RCbFinalizeMapSourceToProductLib (PRODUCT)
'@w   |
'@w   |--> ThisWorkbook>Maps Nothing : loading-error message ; mxMaps>TestingMap Nothing : failure message
'@w   `--> mxMapSourceSheet>FinalizeMapSource(role)   (on mxMaps>TestingMap, 'workflow' 3.1)
'@w        |--> mxMapsLibraries>TargetRole : the target library when no role is given
'@w        |--> mxMaps>BeingModifiedMapSrcKey : modify in place only when the original lives in the target
'@w        |     library (mxMapsLibraries>SheetByFullKey on that key, >LibraryOf) ; otherwise the creation path -
'@w        |     DERIVATION : the edited copy becomes a new source (see 'conception' 2.09)
'@w        |--> mxMapsLibraries>LibraryOfSheet / >WriteTargetLibrary : the target library ; a PRODUCT target with
'@w        |     no product library in sight is an informed refusal ; mxMapsLibrary>IsWritable checked before
'@w        |     anything is destroyed or moved
'@w        |--> mxMapSourceSheet>DataTableChecked and >MapDrawingChecked : else warns and exits
'@w        |--> MsgBox (modify) : replace the original (Yes) / keep it and land a new source (No) / cancel -
'@w        |     confirmed before any destruction ; cancel offers to delete the working copy, then exits
'@w        |--> mxMapSourceSheet>SetSettingsMapAddInAddingDate (first finalization only) and
'@w        |     >SetSettingsMapCreditSourceLastModifiedInAddIn : the two dates the add-in stamps itself
'@w        |--> Shapes.Delete, Comments.Delete : test drawing and comments removed ;
'@w        |     mxMapsSheets>DeleteSheet : the example sheet dropped
'@w        |--> MODIFY : mxMapsSheets>ReplaceSheetContents overwrites the original's content - identity,
'@w        |     codename and every backup reference kept ; the copy deleted ; mxMapsLibraries>SaveLibrary
'@w        |--> add or derive : mxMapsLibraries>MoveSheetToLibrary moves the sheet in and returns its final
'@w        |     codename ; mxMapsTranslationAuthoring>DeriveTranslationMatrix deals with the inherited
'@w        |     TRANSLATIONSHEET pointer ('workflow' 4.3)
'@w        |--> MsgBox : success, naming the library the source landed in
'@w        |==> mxMapsTranslationAuthoring>CreateTranslationMatrix : offered unless the original was
'@w        |     replaced or its matrix carried over (DeriveTranslationMatrix True) - see 'workflow' 4.1
'@w        |--> mxMapsSourcesSearch>Invalidate : the catalogue index is stale (see 'conception' 1.026)
'@w        `--> mxMaps>TestingMap = Nothing


'@w#3. Map sources / 3.3 Modifying or deactivating a source
'@w   One step, then 3.1 again. The first entry makes a working copy in the user's workbook ;
'@w   from there the author walks the control and test-draw steps of 3.1 on that copy, and
'@w   finalizes it as 3.2. The second entry is not a command of its own - it is that reuse,
'@w   written down so the reader does not look for one.
'@w
'@w > mxMaps>ProcessMapSources
'@w   (MODIFYMAPSOURCE or ACTIVATEMAPSOURCE chosen in ufMapeXlsmObjects - COptBt_MSMdify, COptBt_MSUnAct ;
'@w   mmodCustomRibbon>RCbHandleMapSources)
'@w   |
'@w   |--> mxMaps>CloseUFormsBeforeLeaving ; mxMaps>MapSourcePendingAction = the action, read by ufMapsInfos
'@w   |     for its whole life, set back to NONE when it returns (and on error)
'@w   `==> ufMapsInfos>UserForm_Activate : all sources listed (not only the available ones), the command
'@w         button captioned for the action (see 'workflow' 6.21)
'@w         |--> ufMapsInfos>coMapsTrvw_NodeSelected : mxMaps>SourceSheetForNewMap bound on the exact file
'@w         |     (mxMapsLibraries>SheetByFullKey), settings and sectors tree shown
'@w         `--> ufMapsInfos>CmdBtn_ChsnMap_Click : Unload fires ufMapsInfos>UserForm_QueryClose, per pending action
'@w               |--> ACTIVATE : MsgBox confirmation ; mxMapSourceSheet>SetSettingsIsAvailableForDrawing
'@w               |     flipped ; mxMapsSourcesSearch>Invalidate ; ufMapsInfos>RefreshSourceInfosAndTreeView -
'@w               |     the form stays open (Cancel)
'@w               `--> MODIFY : mxMaps>TestingMap = Nothing ; the clicked sheet the wrapper holds
'@w                     (mxMapSourceSheet>SourceSheet ; then mxMapsSheets>SetSheet by name in the add-in -
'@w                     legacy ; nowhere : raises) ; mxMaps>BeingModifiedMapSrcKey = its full key
'@w                     (mxMapsLibraries>MakeMapSourceKey) ;
'@w                     mxMapsLibraries>CopySheetToActiveWorkbook : a working copy in the user's workbook
'@w
'@w > On the working copy : mmodCustomRibbon>RCbControlMapSource and >RCbTestMapDrawing ('workflow' 3.1), then
'@w   mxMapSourceSheet>FinalizeMapSource ('workflow' 3.2) - modify in place when the original lives in the
'@w   target library, derivation otherwise (a PRODUCT source is never overwritten, see 'conception' 2.09)


'@w#4. Translation matrices / 4.1 Creating a translation matrix
'@w   Three ways to ask, one creator. Whatever asks - a form, a ribbon button, or the
'@w   finalizing of a source - everything lands on >CreateTranslationMatrix, which is where
'@w   the refusals live.
'@w
'@w   THE THREE WAYS TO ASK
'@w   - mxMaps>ProcessMapSources / mxMapsGroupsListSheet>ProcessGroupsLists (ADDTRANSMATRIX chosen in
'@w     ufMapeXlsmObjects, COptBt_TMtxAdd) : the owner picked among the sources or lists without a matrix
'@w     (GetOwnersWithoutTranslationMatrix)
'@w   - mxMapSourceSheet>FinalizeMapSource : a source just added, or derived with no matrix to carry
'@w     ('workflow' 3.2)
'@w   - mxMapsGroupsListSheet>GenerateGroupsListFromMatrix : the question of its closing message, for the
'@w     list just generated ('workflow' 5.2)
'@w
'@w   Nothing durable before confirmation. The creator builds a draft only : the matrix, the
'@w   owner's link to it and the library save all happen when the translation is finalized ('workflow'
'@w   4.3). A draft lost - deleted by hand, workbook closed without saving - leaves nothing behind.
'@w
'@w > mxMapsTranslationAuthoring>CreateTranslationMatrix(type, owner)
'@w   |
'@w   |--> mxMapsTranslationAuthoring>PendingTranslationMatrixName : refused while a draft is pending (one at a time)
'@w   |--> mxMapsLibraries>SheetByCodeName : the owner, by its codename - in no library : raises
'@w   |--> mxMapSourceSheet>GetSettingsMapTranslationShtCodeName : a source that already has a matrix is a
'@w   |     state, not a failure - editing it is offered (EditTranslationMatrix, 'workflow' 4.2)
'@w   |--> mxMapSourceSheet>Get18nMatrixSheetArray / >GetSettingsMapLanguage : seed rows and native language
'@w   |     of a source - a sector whose code its level's code list holds gets no row (see 'conception' 1.025,
'@w   |     resolving a name through the list) ; mxMapsGroupsListSheet>Get18nMatrixSheetArray / >GroupsListLanguage : of a list
'@w   |--> mxMapsTranslationAuthoring>IsUserEditable : the owner must live in a USER library (or a dev
'@w   |     build) - a PRODUCT owner is derived first (see 'conception' 2.09)
'@w   |--> mxMapsSheets>SetNewSheet : the draft created in the active workbook, named after the owner
'@w   |     (MatrixSheetName) ; header written (key | text type | "Source language" | the source's own
'@w   |     language) and seed rows pasted
'@w   |--> mxMaps>MatrixBeingEditedCopyCodeName / >MatrixBeingEditedCopyWorkbook = the draft,
'@w   |     >MatrixBeingEditedOwnerCodeName / >MatrixBeingEditedWorkbook = its owner, >MatrixBeingEditedCodeName
'@w   |     = "" (no matrix yet), >MatrixBeingEditedIsNew = True
'@w   `--> MsgBox ; the ribbon's import and discard buttons follow at the next sheet activation, and
'@w         "Show an example" greys out while a draft is pending (mmodCustomRibbon>RCbShowMapSourceExampleGetEnabled)
'@w   N.B. translating = filling language columns in the draft, one column per language code ; the
'@w        first one is the source's own language, where its proper wording goes.


'@w#4. Translation matrices / 4.2 Editing an existing matrix
'@w > mxMaps>ProcessMapSources / mxMapsGroupsListSheet>ProcessGroupsLists
'@w   (EDITTRANSMATRIX chosen in ufMapeXlsmObjects, COptBt_TMtEdit) : the matrix picked among the editable ones of the mode (mxMapsTranslationAuthoring>GetEditableTranslationMatrices)
'@w   |
'@w   |--> mxMapsTranslationAuthoring>EditTranslationMatrixByKey : the combo key (mxMapsLibraries>MakeMapSourceKey
'@w   |     of the matrix) resolved by >SheetByFullKey - not found : raises
'@w   `--> mxMapsTranslationAuthoring>EditTranslationMatrix(workbook, matrix)
'@w         |--> mxMapsTranslationAuthoring>PendingTranslationMatrixName : refused while a draft is pending
'@w         |--> mxMapsSheets>SetRequiredSheetByCodeName : the matrix resolved in that workbook only ;
'@w         |     mxMapsTranslationAuthoring>IsUserEditable - a PRODUCT matrix : derive its source first
'@w         |--> mxMapsSheets>CopySheetTo : an editing copy placed in the user's workbook
'@w         `--> mxMaps>MatrixBeingEditedCodeName = the matrix, >MatrixBeingEditedWorkbook = its workbook,
'@w               >MatrixBeingEditedCopyCodeName / >MatrixBeingEditedCopyWorkbook = the copy,
'@w               >MatrixBeingEditedIsNew = False : a discard keeps the matrix ('workflow' 4.3)


'@w#4. Translation matrices / 4.3 Importing back, discarding, guarding the close
'@w   Four ways out of a draft, and a fifth entry that is not one : import it back, discard it, be
'@w   asked at closing time, or delete it by hand. Only one draft exists at a time, so the four are
'@w   exclusive. The fifth entry, >DeriveTranslationMatrix, is where a matrix is derived when a source
'@w   is finalized ('workflow' 3.2) or a list copy is saved as a new list ('workflow' 5.3) - it
'@w   creates, it does not close.
'@w
'@w > The draft's ribbon : group grNewMapSource, the source-authoring group, shown on a source being
'@w   authored and on the draft - mmodCustomRibbon>RCbNewMapSourceGetVisible asks, for the draft,
'@w   mxMapsTranslationAuthoring>IsDraftSheet (same workbook, same codename ; False for a chart sheet) ;
'@w   never on a library sheet. Leave the draft and the group goes, come back and it returns
'@w
'@w > mmodCustomRibbon>RCbAddTranslationMatrix
'@w   (enabled while a copy is pending : >RCbAddTranslationMatrixGetEnabled)
'@w   |
'@w   |--> mxMapsTranslationAuthoring>PendingTranslationMatrixName : the draft's codename
'@w   |--> mxMapsTranslationAuthoring>ControlTranslationMatrix
'@w   |    |--> mxMapsLocalizer>LocalizedStringsTable : declared languages missing from LocalizedStrings (the
'@w   |    |     map chrome would fall back on the interface language)
'@w   |    |--> Worksheet.UsedRange : untranslated cells of the translation columns of the draft, looked for
'@w   |    |     in its workbook (mxMaps>MatrixBeingEditedCopyWorkbook), not the active one
'@w   |    `--> nothing to report : go, with no message ; otherwise a MsgBox report asks whether to
'@w   |          import anyway
'@w   |--> mxMapsTranslationAuthoring>ImportTranslationMatrixToAddIn, only when the control says go (only
'@w   |    |     the draft being edited ; the state read once into locals - deleting the draft resets it,
'@w   |    |     see below)
'@w   |    |--> new matrix : mxMapsSheets>SetNewSheet in the owner's workbook (mxMaps>MatrixBeingEditedWorkbook)
'@w   |    |     - the matrix created now, named after its owner ; existing : resolved there by its codename
'@w   |    |--> the matrix cleared, the draft's used range written into it (text format first)
'@w   |    |--> NEW : the owner pointed to it only now (SetSettingsMapTranslationShtCodeName /
'@w   |    |     SetGroupsListTranslationSheetCodeName) ; a new matrix that fails before this link is removed
'@w   |    |--> Worksheet.Delete : the draft deleted ; mxMaps>MatrixBeingEdited* reset (>ResetEditingState) -
'@w   |    |     on the error exit too
'@w   |    `--> mxMapsLibrary>SaveLibrary : the library the matrix lives in (mxMapsLibraries>LibraryOfSheet) ;
'@w   |          message
'@w   `--> mmodCustomRibbon>InvalidateRibbon, after an import only
'@w
'@w > mmodCustomRibbon>RCbDiscardTranslationMatrix
'@w   |
'@w   |--> mxMapsTranslationAuthoring>DiscardTranslationMatrix
'@w   |    |--> mxMapsSheets>SetSheetByCodeName in the draft's workbook : the draft deleted
'@w   |    `--> mxMaps>MatrixBeingEdited* reset (>ResetEditingState) - nothing else to undo : a new matrix
'@w   |          was never written, an edited one is rewritten only at the import
'@w   `--> mmodCustomRibbon>InvalidateRibbon
'@w
'@w > mxMapsTranslationAuthoring>GuardTranslationMatrixOnClose
'@w   (closing with a copy pending - called by ThisWorkbook>Workbook_BeforeClose and mxAppEventsManager>coAppEvent_WorkbookBeforeClose)
'@w   |
'@w   |--> no draft pending, or a closing user workbook that is not the draft's
'@w   |     (mxMaps>MatrixBeingEditedCopyWorkbook, compared with Is) : nothing ; the add-in closing always asks
'@w   `--> MsgBox : Yes = ControlTranslationMatrix, then ImportTranslationMatrixToAddIn when it says go - the
'@w         same gate as the ribbon ; No = DiscardTranslationMatrix ; Cancel = the closing cancelled - and
'@w         still cancelled when a draft remains pending after the choice
'@w
'@w > mxAppEventsManager>coAppEvent_SheetBeforeDelete
'@w   (any sheet about to be deleted)
'@w   |
'@w   `--> mxMapsTranslationAuthoring>ReleaseDraftOnDelete : the draft deleted by hand (>IsDraftSheet : same
'@w         codename, same workbook) resets the editing state ; nothing was written for a new matrix, an edited
'@w         one keeps its library content ; the ribbon follows at the next SheetActivate
'@w
'@w > mxMapsTranslationAuthoring>DeriveTranslationMatrix
'@w   (from mxMapSourceSheet>FinalizeMapSource, 'workflow' 3.2 ; mxMapsGroupsListSheet>SaveGroupsListCopy,
'@w   'workflow' 5.3)
'@w   |
'@w   |--> the original's pointer : a source through mxMapSourceSheet>SetSourceSheetIdentity (wrappers
'@w   |     on both sources), a list on its sheet (mxMapsGroupsListSheet>ListSheetTranslationCodeName)
'@w   |--> mxMapsLibraries>SheetByKey : the original's matrix, in the original's library
'@w   |--> mxMapsSheets>CopySheetTo : the matrix copied into the derived owner's own library and pointed
'@w   |     to (SetSettingsMapTranslationShtCodeName / SetListSheetTranslationCodeName) ;
'@w   |     mxMapsLibraries>SaveLibrary
'@w   `--> the same setter with "" (ClearPointer) : nothing to carry over - the inherited pointer cleared


'@w#5. Groups lists / 5.1 Creating a groups matrix
'@w   One form, one creator : the form collects the choices, >CreateGroupsMatrixSheet builds
'@w   the sheet from them. Same shape as 4.1, and the refusals live in the creator too.
'@w
'@w > mxMapsGroupsListSheet>ProcessGroupsLists
'@w   (mmodCustomRibbon>RCbHandleGroupsLists ; ufMapeXlsmObjects shown in groups mode, ADDGROUPSLIST chosen)
'@w   |
'@w   |--> ufMapeXlsmObjects : the choice ; it hides, the orchestrator unloads it (see 'conception' 3.05)
'@w   |--> mxMaps>CloseUFormsBeforeLeaving : the windows open on the sheet left, closed with the user's leave
'@w   |--> mxMapsGroupsListSheet>PendingGroupsMatrix : a GMtx sheet still open in any workbook is a matrix in
'@w   |     progress - named in a MsgBox, nothing else started (one at a time)
'@w   `--> ufAddNewGroupsMatrix>Show (modal ; mmodCustomRibbon>DisplayMapeXlsmTab before and after)
'@w         |--> ufAddNewGroupsMatrix>UserForm_Activate : every source (mxMaps>GetAvailableMapSources,
'@w         |     composite keys), its levels (>CmbBox_SrcSlct_Change / >CmbBox_LvlSlct_Change), the mode
'@w         |     (TAGS / PARTITION), a title, the label language (one of mxMapsLocalizer>ContentLanguages ;
'@w         |     interface language preselected, then the
'@w         |     source's own language once a source is picked) and,
'@w         |     optionally, the code space of the groups - an editable combo fed per source and level
'@w         |     (>RefreshLevelCodeSpaces)
'@w         |--> ufAddNewGroupsMatrix>CmdBtn_CrtGMtx_Click (enabled once source, level, title and language are set)
'@w         |    `--> mxMapsGroupsListSheet>CreateGroupsMatrixSheet (detailed below) ; MsgBox ; the form unloads
'@w         `--> ufAddNewGroupsMatrix>UserForm_QueryClose : closed without creating, nothing to undo
'@w
'@w > mxMapsGroupsListSheet>CreateGroupsMatrixSheet(source key, level, mode, title, language, groups space)
'@w   |
'@w   |--> mxMapsLibraries>GetMapSourceKeyComponents / >SheetByFullKey : the source resolved on its full key
'@w   |--> mxMapSourceSheet>GetSourceSectorsAtLevel : its sectors at that level - none : raises
'@w   |--> mxMapsCodeSpacesSheet>CodeSpaceTerritory : the groups' taxonomy node, when their code space says it
'@w   |--> mxMapsSheets>SetNewSheet (GROUPSMATRIX) : added to the user's workbook, named after its codename ;
'@w   |     the "checked" mark cleared (a new matrix may take a deleted one's codename)
'@w   |--> Cells (metadata, H-I) : source key, level, the level's code space (GetSettingsCodeSpaceOfLevel),
'@w   |     mode, title, language, groups code space - labels in the interface language (>WriteSheetLabels)
'@w   |--> Cells (headers) : A-B and D-E from LocalizedStrings ; C composed by >GroupIDHeader (capitals, no
'@w   |     "_", a code of the space or a free one, the length to keep) ; F by >TaxonomyNodeHeader
'@w   |     (pre-filled, editable, or free)
'@w   |--> Cells (columns A-B) : SourceID and label of every sector of the level, formatted as text (a
'@w   |     numeric-looking code would lose its leading zeros) ; F : the groups' node on every row, when known
'@w   `--> Range.Activate : the cursor waits on the first group code (C)
'@w
'@w > mmodCustomRibbon>RCbPickGroupsTaxonomyNode  (an aid, at any time - on a list's working copy too, 5.3)
'@w   |
'@w   `--> mxMapsGroupsListSheet>PickGroupsTaxonomyNode : the selected cells of the node column (F) ;
'@w         ufTaxonomyNodePicker (tree collapsed, the first cell's node shown) - modal, hidden on the choice,
'@w         unloaded by the caller ; the node written on every row of the selected groups, a selected row
'@w         with no group on its own
'@w   N.B. the user types the group code, long label, short label and taxonomy node (see 'conception' 1.021).


'@w#5. Groups lists / 5.2 Controlling and generating the list
'@w   Two steps, the second enabled by the first : only an explicit control that passes enables
'@w   "Add to my library"  - and the generation controls again, silent, for a change
'@w   made after it.
'@w
'@w > mmodCustomRibbon>RCbControlGroupsList
'@w   (on a matrix ; on a list's working copy the same button runs 'workflow' 5.3)
'@w   |
'@w   |--> mxMapsGroupsListSheet>ControlGroupsMatrix
'@w   |    |--> mxMapsGroupsListSheet>GMtxMeta : the source key - a gap means a tampered sheet
'@w   |    |--> mxMapsGroupsListSheet>SourceOfMatrix ; mxMapSourceSheet>GetSourceSectorsAtLevel : the sectors
'@w   |    |     the source really holds at that level ; >GetSettingsPaddedIDLength : the map's code width ;
'@w   |    |     >GetSettingsMapTaxonomyID : the source's node
'@w   |    |--> Range.Value : the table read into the engine's rows - a row with a sector and a group (or a
'@w   |    |     label) is a definition and a membership ; a row with no group is out-of-group, never a fault
'@w   |    |--> mxMapsGroupsListSheet>CheckGroupsRows : the shared rules (see 'conception' 1.021, control)
'@w   |    |--> the mark (csCheckedGroupsMatrixKey) : set when it passes, cleared when it fails
'@w   |    `--> MsgBox : faults (25 written, the rest counted) and retired-code notes ; passed with nodeless
'@w   |          groups and a source node : Yes files them there (>FileNodelessGroups)
'@w   `--> mmodCustomRibbon>InvalidateRibbon : "Add to my library" follows the mark
'@w         (mxMapsGroupsListSheet>IsCheckedGroupsSheet)
'@w
'@w > mmodCustomRibbon>RCbAddGroupsListToLibrary (enabled by the mark)
'@w   |
'@w   `--> mxMapsGroupsListSheet>GenerateGroupsListFromMatrix
'@w        |--> mxMapsGroupsListSheet>ControlGroupsMatrix (silent) ; faults : run again to report them
'@w        |--> mxMapSourceSheet>GetSourceSectorsAtLevel : the sectors' long and short labels (Label1 / Label2)
'@w        |--> Range.Value : the table read - each group's labels and first non-empty taxonomy node, each
'@w        |     sector's groups
'@w        |--> fmodArraysFunctions>Sort : groups sorted alphabetically, stable from one generation to the next
'@w        |--> mxMapsLibraries>CopySheetToActiveWorkbook (mxMapsSheets>TemplateSheet groups) : the list sheet,
'@w        |     authored in the visible workbook
'@w        |--> >WriteSheetLabels : the template's texts in the interface language ; translation pointer emptied
'@w        |--> Cells (groups block) : ParentedID = token, SourceID = GroupID, labels, node ; metadata : title,
'@w        |     language, CODESPACES (the key column's space, plus GroupID1=<space> when the groups declare
'@w        |     one), mode
'@w        |--> Range.Value (membership matrix) : one write over the fixed frame - 5 key columns, Label1 /
'@w        |     Label2 (read by people only), then TAGS = one boolean column per group, PARTITION = one
'@w        |     "GroupID1" column holding the GroupID ; keys and group codes formatted as text
'@w        |--> mxMapsLibraries>MoveSheetToLibrary : into the target library (USER unless a dev flow raised it),
'@w        |     returning the list's final codename
'@w        |--> mxMapsSheets>DeleteSheet : the matrix deleted, its work done ; the mark cleared ; its workbook
'@w        |     saved when it is a library
'@w        `--> MsgBox : the list, its library, its groups and sectors, the spaces it pairs with, what comes
'@w              next - and "create its translation matrix now ?" : Yes =
'@w              mxMapsTranslationAuthoring>CreateTranslationMatrix (GROUPSTRANSLATION, 'workflow' 4.1)
'@w   N.B. the translation is offered in the closing message : a ribbon step would live on the matrix,
'@w        which this deletes.


'@w#5. Groups lists / 5.3 Modifying an existing list
'@w   A working copy, then the two steps of 5.2 on it. The list is never edited in its library ;
'@w   the copy is checked by its own reader and saved over its original - or as a new
'@w   list when the original cannot be written.
'@w
'@w > mxMapsGroupsListSheet>ProcessGroupsLists
'@w   (MODIFYGROUPSLIST chosen in ufMapeXlsmObjects, COptBt_MSMdify : the list picked in CmbBox_GLstMdf -
'@w   mxMapsGroupsListSheet>GetAvailableGroupsLists ; none picked : MsgBox, the form stays open)
'@w   |
'@w   |--> mxMaps>CloseUFormsBeforeLeaving
'@w   `--> mxMapsGroupsListSheet>StartGroupsListModification(codename)
'@w        |--> >PendingGroupsListCopy : a copy still open in any workbook is named, nothing starts
'@w        |--> mxMapsLibraries>RequiredSheetByCodeName / >LibraryOfSheet : the original and its library ;
'@w        |     >MakeMapSourceKey : its full key kept (csBeingModifiedGroupsListKey) ; the mark cleared
'@w        |--> mxMapsLibraries>CopySheetToActiveWorkbook : the working copy, under a codename of its own
'@w        |--> Worksheet.Activate under a mxMapsSheetSwitchByCodeHold ; mmodCustomRibbon>DisplayMapeXlsmTab
'@w        `--> MsgBox : the copy made ; a shipped original (library not writable) will become a new list
'@w
'@w > On the copy, grNewGroupsList routes on mmodCustomRibbon>IsGroupsListCopyActive
'@w   (mxMapsSheets>IsAGroupsListWorkingCopy : a Grps sheet outside any library)
'@w   |--> the node button : mxMapsGroupsListSheet>PickGroupsTaxonomyNode, on column H of the groups block
'@w   |--> step 1 "check the list" : mxMapsGroupsListSheet>ControlGroupsList
'@w   |    |--> >ReadGroupsListRows : the metadata ; the CODESPACES pairs (GroupID1 = the groups' space, the
'@w   |    |     first other column = the key the sectors are read from) ; the groups block D-H ; the
'@w   |    |     membership matrix from J, read the way a map reads it (mxMapSourceSheet>
'@w   |    |     GetNewMapGroupsBySourceID) ; the structure faults on the way, and whether the memberships
'@w   |    |     could be read at all
'@w   |    |--> >CheckGroupsRows : the shared rules, no source (no sector set, no map width)
'@w   |    |--> notes : groups with no sector (memberships read only) ; groups of the original dropped
'@w   |    |     (mxMapsLibraries>SheetByFullKey on the kept key) ; a translation pointer naming nothing
'@w   |    `--> the mark (csCheckedGroupsListKey, explicit control) ; MsgBox ; then, in the ribbon
'@w   |          callback, mmodCustomRibbon>InvalidateRibbon
'@w   `--> step 2 "save to my library" (enabled by the mark) : mxMapsGroupsListSheet>SaveGroupsListCopy
'@w        |--> >ControlGroupsList (silent) ; faults : run again to report them
'@w        |--> mxMapsLibraries>SheetByFullKey : the original ; mxMapsLibrary>IsWritable : can it be replaced
'@w        |--> writable : MsgBox Yes / No / Cancel - Cancel : >AbandonGroupsListSave offers to delete the copy
'@w        |--> Yes : mxMapsSheets>ReplaceSheetContents over the original - sheet, codename and translation
'@w        |     pointer kept, the maps follow ; the copy deleted ; the library saved
'@w        |--> No, or not writable : the target library checked writable ; InputBox : the new list's name,
'@w        |     prefilled - cancelled : >AbandonGroupsListSave ; mxMapsLibraries>MoveSheetToLibrary ;
'@w        |     mxMapsTranslationAuthoring>DeriveTranslationMatrix : the original's matrix follows, or the
'@w        |     inherited pointer is cleared ; the library saved
'@w        `--> keys and mark cleared ; mxMapsSourcesSearch>Invalidate (the catalogue pairs sources with
'@w              lists) ; MsgBox
'@w   N.B. the original is found by the full key kept at the start. Lost - a VBA reset, or the original
'@w        deleted since -, the copy can only become a new list.


'@w#6. Maps / 6.1 Adding a new MapeXlsm sheet
'@w   Two commands add a map sheet : the ribbon button and the button the add-in puts in the
'@w   sheet-tab context menu ; both run the same flow (mxMaps>AddNewMapSheet). A sheet added with
'@w   Excel's own UI stays a plain sheet : the event only handles the selection pane of the sheet left.
'@w
'@w > mmodCustomRibbon>RCbNewMapSheet  /  mmodCustomMenus>RCbCustomizedInsert
'@w   (a map sheet is added from the ribbon, or from the sheet-tab context menu)
'@w   |
'@w   |--> Bootstrap
'@w   |    |--> New mxMaps : initializes ThisWorkbook>Maps if necessary
'@w   |    `--> New mxAppEventsManager : resets the application events manager
'@w   |--> mxMaps>CloseUFormsBeforeLeaving : the windows open on the sheet closed with the user's leave,
'@w   |     or nothing happens
'@w   |--> mxMapsSheets>SetNewSheet : adds the blank sheet, neutralizing the new-sheet event for its own Add
'@w   `--> mxMaps>AddNewMapSheet   (the flow lives in one place)
'@w         |--> ActiveWorkbook.Sheets(Count) : takes the blank sheet the caller added - its name is the one the user sees
'@w         |--> mxMaps>LeaveActiveMap : closes the previous real map (>UnSetActiveMap saves its attributes,
'@w         |     stops its watch), then mxMaps>ActiveMap = Nothing for the whole wizard (see 'conception' 3.11)
'@w         |--> mxMaps>MapDrawingInProgress = True ; >MapSourcePendingAction = ADDMAP
'@w         |--> mxMapsSheets>DeleteSheet ; >SetNewSheet (map) : replaces the blank sheet by a map template copy
'@w         |     carrying its name, under a codename of its own (see 'conception' 2.01)
'@w         |==> mxMaps>ProcessNewMap (see 'workflow' 6.2)
'@w         `--> mmodCustomRibbon>DisplayMapeXlsmTab
'@w
'@w
'@w > mxAppEventsManager>coAppEvent_WorkbookNewSheet
'@w   (a sheet is added to a user workbook using Excel default UI)
'@w   |
'@w   |--> wb.Name = ThisWorkbook.Name : exits for a sheet added to the add-in itself
'@w   |--> mxAppEventsManager>SheetBeingAdded (cpSheetBeingAdded = True) : the class flag - selection-pane handling of the leaving map
'@w   |--> mxMaps>RememberAndHideSelectionPane : on the previous sheet (see 'conception' 3.09)
'@w   |--> mmodCustomRibbon>DisplayMapeXlsmTab
'@w   |--> mxMaps>MapSheetToAddType : Select Case
'@w   |     |--> STANDARDXL : nothing
'@w   |     |--> MAP : mxMaps>AddNewMapSheet - unreachable while no caller arms MapSheetToAddType before an
'@w   |     |     unguarded Add ; kept so that route stays correct if one ever does
'@w   |     `--> DATA / MAPSOURCE / GROUPS : nothing here (created by their own flows)
'@w   |--> mxMaps>MapSheetToAddType = STANDARDXL : reset
'@w   `--> ErrH : mxMaps>MapDrawingInProgress = False, >ActiveMap = Nothing, the half-built map removed (mxMaps>RemoveMap)
'@w


'@w#6. Maps / 6.2 Map drawing sequence
'@w > mxMaps>ProcessNewMap
'@w   (the transactional wrapper ; the map sheet was just created from the template by mxMaps>AddNewMapSheet, 'workflow' 6.1)
'@w   |
'@w   |--> mmodCustomRibbon>DisplayMapeXlsmTab : displays the map custom ribbon tab
'@w   |--> mxMapsSourcesSearch>EnsureIndexBuilt : under the wait window - before any form (see 'conception' 1.026 / 3.05)
'@w   |==> ufMapsInfos>Show : the catalogue (filters, taxonomy, sources and sources groups). It poses nothing for
'@w   |     the new map : it previews on a scratch map (see 'workflow' 6.21)
'@w   |--> ufMapChoice>Show, unless mxMaps>MapDrawingCanceled : the tree of the source's sectors and groups, the
'@w   |     neighbours, the background choice, the groups list and group (possibly pre-armed by the catalogue)
'@w   |    |--> mxMaps>AddMap : the mxMap created and registered under the sheet codename
'@w   |    |--> ufMapChoice>coTrvw_NodeCheckChanged (and the selection helpers) : the neighbour proposal,
'@w   |    |     then >SyncSourceLandsAvailability - "Lands outside the perimeter" offered only when the
'@w   |    |     selection covers the whole source (see 'conception' 1.11)
'@w   |    |     - the tri-state tree : a click advances the box, empty -> checked (the selection, cascading
'@w   |    |       to the subtree) -> greyed (a neighbour, that node only) -> empty. With "Neighbouring
'@w   |    |       sectors in grey" ticked, ticking sectors greys their unticked siblings ; greying a group
'@w   |    |       greys its direct children. The tree checkbox is a render, not a state (see 'conception' 3.06)
'@w   |    |     - >IsSourceExtentCovered : a node is covered when ticked or greyed, or when every child is ;
'@w   |    |       a drawn node stops the descent, so a region drawn at its own level covers its departments
'@w   |    |     - the availability is recomputed after every change of the selection : tree clicks, the
'@w   |    |       neighbours switch, the select-all / by-group / by-level helpers, a new tree. Checked set
'@w   |    |       by code raises no event : each of those callers resyncs itself ; a greyed box keeps its
'@w   |    |       tick for later
'@w   |    `--> ufMapChoice>UserForm_QueryClose : the selected groupedIDs (SelectedGroupedIDs) and the
'@w   |          neighbours (SelectedNeighbourIDs) go to mxMaps>SourceSheetForNewMap ; the language and the
'@w   |          choices (BackgroundChoice, AreInlandWatersDrawn, AreSourceLandsDrawn = the box's Value and
'@w   |          Enabled) go to the mxMap being drawn - the whole wizard contract (see 'conception' 4.10
'@w   |          for the scripted bypass)
'@w   |--> mxMaps>RemoveMap ; mxMapsSheets>DeleteSheet : if wizard's canceled - the mxMap is removed and the sheet deleted, nothing survives
'@w   |--> mxMap>DrawMap
'@w   |    |--> mxMapSourceSheet>SetSourceSheetIdentity : source identity on the map's own wrapper ;
'@w   |    |     >LoadMapSourceSettingsArray ; >SetPaddedIDLength ; mxMapIDsHandler>DefineIDLengths
'@w   |    |--> mxMapSourceSheet>InitSourceSectors / >InitSourceBackgroundShapes ; label ; AreGroupsStatic ; GrpsLstSheetCodeName
'@w   |    |--> mxMapLayout>InitMapLayout
'@w   |    |--> mxSectorsGroups>InitStatic, or >InitDynamic (list, group)
'@w   |    |--> mxSectors>Init (the selected groupedIDs) ; DrawMap then raises SELECTIONMATCHESNOSECTOR when
'@w   |    |     a non-empty selection retains nothing (see 'conception' 1.11) ; GroupID / GroupedID set on
'@w   |    |     the sectors and on the matching source sectors
'@w   |    |--> mxSectorsGroups>SetGroupsMembers ; >Remove : every group left empty by the selection, static
'@w   |    |     or dynamic
'@w   |    |--> mxMapLabels>Build : the label table, every language at once (see 'conception' 4.03)
'@w   |    |--> mxMap>SectorsLayersCount ; >InitDefaultColorsCount ; mxMapColoring>InitSettingsForColoring
'@w   |    |--> projection properties ; map metadata ; mxMap>InitGCShapes (geocoding availability and bounds)
'@w   |    |--> mxMapLabels>Save ; mxSectorsGroups>SaveToSheet ; mxMap>SaveSettingsMapSourceSettings ;
'@w   |    |     mxMapBackupSheet>SaveFlagsProjectFlags
'@w   |    |--> mxMapShapes>InitMapShapesAttributesTable
'@w   |    |--> mxSectorShapes>CreateAllSectorShapes : each sector drawn (mxMapShapesDrawer>DrawFreeForm), its
'@w   |    |     anchor point computed on the sub-paths just read (mxMapsSvgPaths>GetAnchorPoint, mxSector>SvgAnchorPoint)
'@w   |    |--> mxSectors>SaveToSheet : after the drawing, which computed the anchor points (see 'conception' 2.08)
'@w   |    |--> mxMap>MeasureDrawnSvgBox : annotates mx-fragment-svgbox before any background (see 'conception' 1.07)
'@w   |    |--> mxBackgroundShapes>DrawBackdrop (BackgroundChoice, AreInlandWatersDrawn, AreSourceLandsDrawn,
'@w   |    |     the selected neighbours) : the neighbours first, then the backdrop (see 'conception' 1.09) ;
'@w   |    |     a choice that is not a mode raises UNEXPECTEDACTION (848)
'@w   |    |--> mxLayers>Load
'@w   |    |--> mxMapFormatter>ScaleMap : fit to paper ; shape references re-resolved afterwards - mass manipulation goes by names
'@w   |    |--> mxSectorsGroups>SetGroupsDimensions (first pass, before data shapes) ; mxMapLayout>SetPrintArea
'@w   |    `--> mxMapShapes>SaveMapShapesAttributesTable ; mxMapBackupSheet>InitProjectFlagsLabelsOnSheet
'@w   |--> mxMaps>SetActiveMap : skipped at sheet creation (SheetActivate on the template copy runs while
'@w   |     MapDrawingInProgress) ; now the backup exists, the full activation applies - selection pane,
'@w   |     chart tips, shapes events watch
'@w   |==> ufDataChoice>Show : opened for the representations (see 'workflow' 6.3)
'@w   |--> mxMaps>MapDrawingInProgress = False, >MapSourcePendingAction = NONE : closes the map-drawing
'@w   |     window, whether the wizard completed or was canceled
'@w   `--> ErrH : captures Err first, rolls the half-built map back through the map it holds
'@w         (mxMaps>RemoveMap, which calls mxMap>ReleaseMap ; the failed sheet deleted in release, kept under
'@w         mxDEBUG),
'@w         then re-raises from the captured locals


'@w#6. Maps / 6.21 Map-sources catalogue navigation (ufMapsInfos)
'@w > ufMapsInfos
'@w   (ADDMAP : from mxMaps>ProcessNewMap, 'workflow' 6.2 ; MODIFYMAPSOURCE or ACTIVATEMAPSOURCE : from mxMaps>ProcessMapSources, 'workflow' 3.3)
'@w   |
'@w   |--> ufMapsInfos>UserForm_Initialize : mxMapSourceSheet>ResetNewMapVariables on
'@w   |     mxMaps>SourceSheetForNewMap, the wizard's scratch wrapper
'@w   |--> ufMapsInfos>UserForm_Activate : captions and tooltips set by hand (each panel and its title) ; the
'@w   |     command button captioned for the pending action ; ADDMAP lists the available sources only ; an
'@w   |     empty filter dictionary ; >PopulateTaxonomyTree (counts per >ListsCouples) and
'@w   |     >PopulateAllSelectorTrees (code space, projection, library, source provider) ; the maps tree
'@w   |     stays empty until a node is picked
'@w   |--> ufMapsInfos>coTxonmyTrvw_NodeSelected : the node becomes the display-node attribute of the filter
'@w   |     (mxMapsSourcesSearch>SetAttributeFilter) ; >PopulateAllSelectorTrees - the selectors follow the
'@w   |     region ; >RefreshSourcesList. A collapsed node with children lists nothing (>ClearSourceSelection)
'@w   |--> ufMapsInfos>coTxonmyTrvw_NodeExpandChanged : its caption (cumulative <-> own count) ; the selected
'@w   |     node replays >coTxonmyTrvw_NodeSelected - what a double-click needs
'@w   |--> ufMapsInfos>coCdSpTrvw_NodeCheckChanged : the cascade, the twins of the same tick
'@w   |     (>SyncCodeSpaceTwins), the CODESPACES attribute written from the ticks (>ReadCheckedCodeSpaces,
'@w   |     each a mxMapsSourcesSearch>CodeSpaceTick pair) ; the other selectors, >RefreshTaxonomyCounts
'@w   |     and >RefreshSourcesList - never the selector that fired (the facet rule, see 'conception' 1.026).
'@w   |     The other selectors' handlers run the same way on their own attribute
'@w   |--> ufMapsInfos>PopulateCodeSpaceTree : the reachable spaces with the nodes of their sources
'@w   |     (mxMapsSourcesSearch>ReachableCodeSpaceNodes) ; types kept on their territory's line of descent
'@w   |     (ufMapsInfos>IsCodeSpaceReachableAt) ; the skeleton to the continent ; a full pass, then the
'@w   |     searched one (ufMapsInfos>MarkCodeSpaceSearch) when CTxBox_CSpSrch holds text ; the ticks
'@w   |     restored, the hidden ones kept
'@w   |--> ufMapsInfos>CTxBox_CSpSrch_Change : >PopulateCodeSpaceTree only - the query does not move
'@w   |--> ufMapsInfos>RefreshSourcesList : the maps tree rebuilt - mxMaps>GetAvailableMapSources in bold, and
'@w   |     under each the sources groups of the node (mxMaps>GetAvailableMapSourceGroups) when >ListsCouples,
'@w   |     a plain header for a source the node does not list ; the selected key found again
'@w   |     (gpcTreeView>RevealByKey under cbRestoringSelection), or >ClearSourceSelection
'@w   |--> ufMapsInfos>coMapsTrvw_NodeSelected : a map clicked (cbRestoringSelection : nothing to do)
'@w   |    |--> >ClearSourceSelection : settings, sectors tree, scratch map, pre-armed slots
'@w   |    |--> a header : gpcTreeView>SelectNodeUI Nothing - no map, the selection withdrawn
'@w   |    |--> mxMapsLibraries>GetMapSourceKeyComponents : library UID, folder, file, codename - and, for a
'@w   |    |     sources group, the groups list and the group, posted on every click as
'@w   |    |     mxMaps>PreArmedGroupsListCodeName / >PreArmedGroupID (empty legs included)
'@w   |    |--> mxMapsLibraries>SheetByFullKey ; mxMapSourceSheet>SetSourceSheetIdentity : the wrapper bound
'@w   |    |     on the exact file ; label, static groups, >SetPaddedIDLength
'@w   |    `--> ufMapsInfos>RefreshSourceInfosAndTreeView : settings listed, the sectors tree drawn (>DisplayTree)
'@w   |--> ufMapsInfos>CmdBtn_ClrFltr_Click : an empty filter, the search emptied, the folds forgotten ;
'@w   |     selectors, counts and maps tree rebuilt
'@w   `--> ufMapsInfos>CmdBtn_ChsnMap_Click (a map must be selected, >SelectedMapKey) : Unload fires
'@w         ufMapsInfos>UserForm_QueryClose
'@w         |--> ADDMAP : nothing here - ufMapChoice takes over, possibly pre-armed ('workflow' 6.2)
'@w         |==> MODIFYMAPSOURCE / ACTIVATEMAPSOURCE : the source actions (see 'workflow' 3.3)
'@w         |--> X during ADDMAP : MsgBox confirms deleting the new map (mxMaps>MapDrawingCanceled = True)
'@w         `--> gpcTreeView>TerminateTree : every tree torn down while its controls are still alive (the
'@w               maps tree and the code-space tree included)


'@w#6. Maps / 6.3 Data shapes adding sequence
'@w   One entry in two cases, plus an independent command. ufDataChoice closes either on a
'@w   first creation or on a modification, and the two are written out separately because what
'@w   they do differs - the same procedure, two states of the map. The third entry stands
'@w   alone : changing the chart type of a data shape that already exists.
'@w
'@w > ufDataChoice>UserForm_QueryClose
'@w   (initial creation)
'@w   |
'@w   `--> mxMap>InitDShpTypesDataDShapes
'@w        |--> mxDataShapeTypes>InitDTypesAndDTypeTokens mxUFrm (reads the real form controls) ;
'@w        |     mxDataShapeTypes>SaveToSheet : initializes and saves DataShapeTypes
'@w        |--> mxMap>DataSheetCodeName (the data-source combo) ; mxData>InitDataTable ; mxData>SaveToSheet :
'@w        |     initializes and saves Data, group values included
'@w        |--> mxSectorsGroups>SetGroupsDimensions : group dimensions, if AreGroupsDefined
'@w        |--> mxDataShapes>CreateAllDataShapes : draws data shapes
'@w        |    |--> mxDataShapes>DrawDataShapes : for each main sector shape and each group, each drawable new
'@w        |    |     type, each new token (containers and labels)
'@w        |    |    |--> mxDataShapes>CreateNewDataShape
'@w        |    |    |--> mxMapShapesDrawer>DrawMapShape (label) / mxDataChart>AddChartShape (chart) ;
'@w        |    |    |     mxDataShapes>AddDataShape : the shape added and registered in the DataShapes collection
'@w        |    |    `--> chart : mxDataChart>AddSeriesToNewChart ; >SetSeriesDataLabelsVisible (default
'@w        |    |          DataLabels) ; >SetChartDefaultFormatting
'@w        |    |--> mxMapShapes>SaveMapShapesAttributesTable
'@w        |    `--> mxMapShapes>Update
'@w        |--> mxMapColoring>ColorAllSectors : colors the sectors - nothing when the colors frame is
'@w        |     unticked, colors being optional (see 'conception' 1.10 and 1.04)
'@w        |--> mxMapColoring>SaveSettingsForColoring : saves the coloring settings
'@w        |--> mxLegendShapes>UpdateAllLegendTypes : builds the legends of the new types (see 'conception' 1.08)
'@w        |--> mxMapShapesEventsWatch>StopWatching ; >StartWatching : resyncs the shapes-events-watch caches
'@w        `--> ErrH : mxMap>RollbackDShpTypesDataDShapes - the data step undone, the map left exactly as it was,
'@w              and the shapes watch re-seeded (StopWatching / StartWatching) : the legends it had registered are gone
'@w              before the data
'@w   N.B. "Pressing the button" = Unload : all the work lives in QueryClose (see 'conception' 3.05).
'@w   N.B. QueryClose also works around the call : on a modification it first offers a backup copy of
'@w        the map sheet (UFM_UFDCHOIC_MSG_TEXT_ADDBACKUPSHEET) ; it sets AreSectorLabelsDrawn (unticked :
'@w        mxDataShapes>DeleteSectorLabelDataShapes) and SectorsLayersCount ; after the call it saves the
'@w        form's controls (mxMapBackupSheet>SaveUfControlsTableUfDChoice), refreshes the ribbon data
'@w        controls (mmodCustomRibbon>InvalidateDataControls) and, on a modification, shows
'@w        UFM_UFDCHOIC_MSG_TEXT_SUCCESSFULUPDATE.
'@w   N.B. QueryClose refuses an unchanged form (UFM_UFDCHOIC_MSG_TEXT_NOMODIFICATIONDONE) unless the data
'@w        sheet no longer matches the map (ufDataChoice>IsDataSheetChangedSinceMap) : validating unchanged
'@w        choices is then the repair - the combos find their column by header.
'@w
'@w > ufDataChoice>UserForm_QueryClose
'@w   (modification)
'@w   |
'@w   `--> mxMap>UpdateDTypesAndDShapes
'@w        |--> mxDataShapeTypes>ClearOnSheet ; >InitDTypesAndDTypeTokens ; >SaveToSheet : resets DataShapeTypes
'@w        |--> mxData>Update : updates Data
'@w        |--> mxDataShapes>ModifyDataShapes : modifies data shapes
'@w        |    |--> mxMap>DataShapeTypesBackup / >DataShapeTypes : identifies common / new / to-delete types and
'@w        |    |     tokens ; updates tokens if the source changed
'@w        |    |--> DataShapes modified (indexed once by the token their name ends with : a chart's
'@w        |    |     container, a standalone label's data token)
'@w        |    |    |--> mxDataChart>DeleteSeriesFromChart (deleted tokens ; on a pie, the point dropped by
'@w        |    |    |     >ModifySeriesFormula) : deletes series
'@w        |    |    |--> mxDataShapes>DeleteDataShapesBatch (the shapes of the deleted types, found by every
'@w        |    |    |     token of the type, and of the deleted tokens of a type of labels ; one batch, the map
'@w        |    |    |     ungrouped first when grouped) : deletes shapes
'@w        |    |    |--> mxLegendShapes>DeleteOrphanItems : the legends whose source type or series token
'@w        |    |    |     is gone (left until ApplyDataToMap, they would make its first Layout raise)
'@w        |    |    |--> mxDataChart>ModifyChartType : each modified type's ChartType
'@w        |    |    |--> mxDataChart>ModifySeriesFormula : token values that changed
'@w        |    |    |--> mxDataChart>AddSeriesToModifiedChart : series added using the tokens' IsNew flag
'@w        |    |    `--> mxDataShapes>DrawDataShapes : new DataShapes using the types' IsNew flag
'@w        |    |--> mxMapShapes>RemoveTokenFromMapShapesAttributesTable : the attribute rows of each deleted
'@w        |    |     token - its shapes and its series labels (see 'conception' 2.07)
'@w        |    |--> the map regrouped when the deletion ungrouped it
'@w        |    `--> mxMapShapes>Update : adds DataShapes to MapShapes
'@w        |--> mxMapColoring>UncolorRemovedLayers : a colors layer whose type was removed goes back to the
'@w        |     fill of a map drawn without colors (white, visible) ; a map never colored is not touched
'@w        |==> mxMap>ApplyDataToMap : colors, every series and its scale, value texts, legends, attributes
'@w        |     table - the modification is applied to the whole map (see 'conception' 1.12)
'@w        |--> mxSectorsGroups>SetGroupsDimensions : computes group dimensions
'@w        `--> mxMapBackupSheet>UpdateArrayUfFrmtngAfterDShpTypesModification : reconciles ufFormatting2 controls
'@w              if formatting was saved (UfFormattingSaved >= 1)
'@w
'@w > mmodCustomMenus>RCbCustomizedChangeChartType  /  mmodCustomRibbon>RCbMyChartChangeTypeButtonOnAction
'@w   |
'@w   |--> the chart type before the dialog kept (exlChtType) ; on a map chart whose type has a hidden
'@w   |     chart : MBX_USRWARNG_MSG_TEXT_CHARTSHIDDENNOTYPECHANGE, refused before the dialog
'@w   |     (mxDataShapes>HasHiddenChartsOfType)
'@w   |--> Application.Dialogs(xlDialogChartType) ; the open forms unloaded
'@w   |--> mxMapsChartTypes>IsSupported(ActiveChart.ChartType) : the type chosen is tested. Refused :
'@w   |     RBN_CSTRIBBN_MSG_TEXT_CHARTTYPENOTSUPPORTED, and mxDataChart>ModifyChartType puts exlChtType back
'@w   `==> mxDataShapes>ModifyDataShapesChartType   (chart-type change)
'@w        |--> the type instance of the clicked chart (DataShapeTypeTokenTypeIDs of its token, e.g. _barCht_T03),
'@w        |     its type part and the new one (mxDataShapeTypes>GetMapShapeTypeFromXlShapeType)
'@w        |--> DataShapeTypes modified
'@w        |    |--> same family (2D <-> 3D) : the instance's tokens retyped (Token ShapeType)
'@w        |    `--> family changed : mxDataShapeTypes>AddDataShapeType, AddToken - the new instance and its
'@w        |          tokens, each token's data list renamed with it (mxData>RenameList, token by token) ;
'@w        |          mxDataShapeTypes>Remove - the old instance
'@w        |--> mxMapBackupSheet>UpdateUfControlsTableUfDChoice : the ufDataChoice saved array ; groups
'@w        |     defined : mxSectorsGroups>SyncCalcSettings / >CalculateAllValues ;
'@w        |     mxMapBackupSheet>SaveTableGrpCalcSettings ; mxData>SaveToSheet
'@w        |--> DataShapes modified : the shapes of this instance only (DataShapeTypeTokenTypeIDs of the
'@w        |    |     shape's token - the old tokens stay in the dictionary until the end of the procedure)
'@w        |    |--> family changed :
'@w        |    |    |--> BuiltInShapeObj.Name : renames the built-in shape
'@w        |    |    |--> mxDataShapes>CaptureCarriedChart : what the new chart takes over (position, anchor,
'@w        |    |    |     title, each data's fill and label), read while the old chart holds its series
'@w        |    |    |--> mxDataShapes>CreateNewDataShape ; >AddDataShape : recreates the DataShape - series
'@w        |    |    |     deleted, ChartType and the new type's ChartStyle set,
'@w        |    |    |     mxDataChart>AddSeriesToModifiedChart, >SetChartDefaultFormatting,
'@w        |    |    |     >SetSeriesDataLabelsVisible ; a label shape type : CreateNewDataShape, AddDataShape only
'@w        |    |    |--> mxDataShapes>ApplyCarriedChart : the new chart given what the old one had
'@w        |    |    `--> mxDataShapes>RemoveItemFromCollection : removes the previous DataShape
'@w        |    `--> same family : mxDataChart>ModifyChartType only - the series are kept, so points and labels
'@w        |          keep their formatting (deleting and re-adding the series would reset
'@w        |          both, and a point's fill is stored nowhere else - see 'conception' 2.07) ; bubble 3D :
'@w        |          >ModifySeriesFormula rewritten after the type
'@w        |--> mxDataShapeTypes>DataShapeTypeTokenTypeIDs rebuilt
'@w        |--> under SuspendWatching : family changed, the new charts laid out (ApplyCommonScale) and put
'@w        |     back on their reference or anchor, the shapes positioned on an old token re-pointed ; same
'@w        |     family, the circle charts laid out and put back on their anchors
'@w        |--> mxDataShapeTypes>SaveToSheet
'@w        |--> family changed : mxMapShapes>RemoveTokenFromMapShapesAttributesTable for each old token ;
'@w        |     when formatting was saved, mxMapBackupSheet>RenameUfFrmtngControlsOfTokens (the carried
'@w        |     controls follow their token), then >UpdateArrayUfFrmtngAfterDShpTypesModification (the old
'@w        |     type's other controls dropped, the new type gets form defaults)
'@w        |--> mxMapBackupSheet>DeleteTableMapShapesAttributes ; mxMapShapes>SaveMapShapesAttributesTable
'@w        |--> mxLegendShapes>UpdateAllLegendTypes : the graduated / composition swatch must follow the chart type
'@w        |--> mxMapShapesEventsWatch>StopWatching ; >StartWatching : shape names may have changed
'@w        `--> mxMapShapes>Update
'@w   N.B. every series of one chart family shares the type part (_barCht) : the instance is the only
'@w        identity of a series (see 'conception' 1.04). Matched by type part, changing one series renamed
'@w        the other's data lists, rebuilt its charts with this one's tokens and purged its attributes
'@w        .

'@w#6. Maps / 6.31 The data sheet : choosing it, filling it, refreshing it
'@w   6.3 draws the data shapes ; this is where the numbers they draw come from. The two are one
'@w   screen (ufDataChoice) but two different acts, and the data one has its own loop, its own
'@w   refusal and its own refresh.
'@w   The data sheet is a sheet of the user's workbook, typed by the user. The add-in creates it
'@w   primed, reads it, and never owns its content : its values are the one thing in the model that
'@w   is never translated (see 'conception' 4.03, store 6).
'@w
'@w > mmodCustomRibbon>RCbDataModify   (the button that opens the data screen)
'@w   |--> no active map : RBN_CSTRIBBN_MSG_TEXT_INITMAPFIRST, and nothing opens
'@w   |--> the sheet the map used has been deleted since (DataShapeTypes.Count > 0 and
'@w   |     DataSheetCodeName no longer resolves) : UFM_UFDCHOIC_MSG_TEXT_DATASHEETDELETED asks
'@w   |     whether to reopen with empty data combos, or to leave
'@w   `--> ufDataChoice (Set uf = New ufDataChoice, registered in ActiveMap.UForms - see 'conception' 3.03)
'@w
'@w THE CHOICE, AND THE LOOP THAT GOES WITH CREATING A SHEET
'@w > mxUfCtrlEventsHDataChoice>DSrcSht   (the data-source combo, routed by >RouteCmbBoxChange)
'@w   |--> first initialization (DataShapeTypes.Count <= 0)
'@w   |    |==> the entry chosen is "a new sheet" : mxMapDataSheet>AddNewDataSheet, then the form
'@w   |    |     sets UnloadCreatingNewDataSource and unloads itself. That is deliberate - the user
'@w   |    |     cannot type into the new sheet while a modal form is up, so the form steps aside and
'@w   |    |     is reopened afterwards. The flag is what tells the reopening apart from a cancel
'@w   |    |==> an existing sheet is chosen : mxUfCtrlEventsHDataChoice>IsDataSheetAccepted turns the
'@w   |    |     verdict of mxMapDataSheet>DataSheetFillState into a message (see 'conception' 1.12) :
'@w   |    |     |--> no key of the map : UFM_UFDCHOIC_MSG_TEXT_NODATAINSELECTEDSHEET - refused
'@w   |    |     |--> no value at all : UFM_UFDCHOIC_MSG_TEXT_NOVALUEINSELECTEDSHEET - refused
'@w   |    |     |--> some data columns without a value : UFM_UFDCHOIC_MSG_TEXT_EMPTYCOLUMNSINSELECTEDSHEET
'@w   |    |     |     names them - kept
'@w   |    |     `--> refused : the combo returns to ListIndex -1, and nothing else changes. The key is a
'@w   |    |           raw SourceID, so a sheet of another source matches nothing ('conception' 4.02)
'@w   |    |--> mxMap>DataSheetCodeName is set from the chosen name (the codename is resolved at that
'@w   |    |     moment, and what the map stores is the codename - see 'conception' 2.06)
'@w   |    `--> the dependent controls are enabled : the data-activation checkboxes, the sector-label
'@w   |          and series frames, the series counter
'@w   `--> a later change (DataShapeTypes.Count >= 1)
'@w        |--> an existing sheet is judged first, the same way : refused, the previous one comes back
'@w        |     (RestorePreviousDataSource) and nothing is asked - a sheet about to be refused is not
'@w        |     offered to confirm
'@w        |--> UFM_UFDCHOIC_MSG_TEXT_CONFIRMNEWSRCSHEET : changing the data source of a map that
'@w        |     already draws shapes is confirmed first ; No puts the combo back to PreviousValue,
'@w        |     events disabled around the write so the change does not re-enter
'@w        `--> Yes on "a new sheet" takes the same unload-and-reopen road as above
'@w
'@w THE SHEET ITSELF
'@w > mxMapDataSheet>AddNewDataSheet
'@w   |--> mxMapsSheets>SetNewSheet with peOBJ_MTYPES_SHTTYPE_DATA, in the active workbook ; the
'@w   |     sheet is named after its own codename
'@w   |--> the map holds no sector : raises peERR_ERRHDL_CODENBR_NODATATODISPLAY. A data sheet primed from
'@w   |     nothing would be a blank the user could not use
'@w   |--> the sectors are written sorted by label (A the long label, B the SourceID), the sheet
'@w   |     being for human eyes ; the key column is set to NumberFormat "@" before the write, or
'@w   |     "01" becomes 1 and the key stops matching (see 'conception' 4.02)
'@w   `--> the header row is localized at creation : WKS_DTASHEET_CLL_VLUE_COLUMNHEADER* (long label,
'@w         parented ID, then three data columns). It is written once, in the interface language of
'@w         that moment, and never relabelled - the user owns the sheet from then on
'@w   N.B. only columns A and B are primed. The data columns are the user's to fill, and the number
'@w        of series they hold is what the series counter of ufDataChoice reads back.
'@w
'@w READING IT
'@w > mxData>InitDataTable   (called from the drawing sequence, see 6.3)
'@w   |--> mxMapDataSheet>GetDataArray : the block bounded by fmodRangesFunctions - the header run, rows
'@w   |     down to the first row empty across the block (see 'conception' 2.06) ; then a dictionary
'@w   |     SourceID -> row, so the walk over the sector shapes is a lookup and not a scan (see
'@w   |     'conception' 4.09)
'@w   |--> one list per data-shape-type token that IsUsedForCalculations, and one entry per main
'@w   |     sector shape
'@w   `--> a sector absent from the sheet, or whose cell is not a drawable value (mxMapDataSheet>
'@w         IsDataValue : not empty, numeric - IsNumeric(Empty) is True), gets the sentinel
'@w         WKS_DTASHEET_CLL_VLUE_NOTDEFINED - a text, not a zero, because zero is a legitimate
'@w         value and would color the sector like any other. mxMapsNumbersUtils>IsNotDefined compares
'@w         it against the same localized string : mxDataChart>SeriesLiteralValue turns it into #N/A -
'@w         nothing drawn ; mxMapShapeText>InitText and mxSectorShape>SetText show it as text.
'@w         mxMapDataSheet>IsColumnAsInMap compares it directly, outside IsNotDefined
'@w   N.B. the sentinel is therefore language-dependent, and it is written into the model. A map
'@w        whose interface language changed between two reads writes a different sentinel : this is
'@w        the one place where store 1 of 'conception' 4.03 leaks into stored data, and it is why every
'@w        comparison should go through IsNotDefined.
'@w
'@w REFRESHING IT
'@w > mmodCustomRibbon>RCbDataSetArrayUpdate
'@w   `--> mxMap>UpdateDataAndDShapes
'@w         |--> no data-shape type yet : RBN_CSTRIBBN_MSG_TEXT_CHOOSEDATAFIRST
'@w         |--> the data sheet no longer resolves : RBN_CSTRIBBN_MSG_TEXT_DATASOURCESHEETNOTFOUND
'@w         |--> mxMapDataSheet>CompareWithMap : a column in use gone or replaced ->
'@w         |     RBN_CSTRIBBN_MSG_TEXT_DATASTRUCTURECHANGED, nothing done (see 'conception' 1.12)
'@w         |--> moved columns re-pointed (mxMap>ApplyMovedColumns), renamed headers taken over
'@w         |     (>ApplyRenamedHeaders : tokens' DataLabel, mxMapBackupSheet>RenameUfDChoiceDataValue) ;
'@w         |     mxDataShapeTypes>SaveToSheet when either happened
'@w         |--> mxData>Update = Clear, then >InitDataTable, then >SaveToSheet : the table is rebuilt
'@w         |     from the sheet and persisted at once, in-sync by construction (see 'conception' 2.06)
'@w         |==> mxMap>ApplyDataToMap : the data applied to the whole map (see 'conception' 1.12)
'@w         `--> RBN_CSTRIBBN_MSG_TEXT_DATAUPDATED
'@w   N.B. a column added to the sheet is not picked up here - the series count belongs to
'@w        ufDataChoice (6.3).
'@w
'@w CHANGING A CHART'S TYPE  (context menu and ribbon ; see 'conception' 1.05)
'@w > mmodCustomMenus>RCbCustomizedChangeChartType / mmodCustomRibbon>RCbMyChartChangeTypeButtonOnAction
'@w   |--> refused before the dialog while a chart of the type is hidden (HasHiddenChartsOfType)
'@w   |--> Application.Dialogs(xlDialogChartType).Show once - it changes the clicked chart before our code
'@w   `--> mxDataShapes>ModifyDataShapesChartType : the type and its tokens, then each chart of the type -
'@w        within one family the series are kept ; across families CaptureCarriedChart / ApplyCarriedChart
'@w        and the new type's style ; laid out and placed ; attributes and form rows renamed by token ;
'@w        legends rebuilt ; the watcher restarted (names changed).
'@w
'@w CUT, DELETE AND SELECT DATA ON A CHART  (Excel's own commands, repurposed in customUI14.xml)
'@w   Each callback leaves the command to Excel (cancelDefault = False) unless the active chart belongs to
'@w   the active map (mmodCustomMenus>IsActiveChartAMapChart) : the other charts keep Excel's behavior.
'@w > mmodCustomMenus>RCbCustomizedCut : refused on a map chart, MNU_SHEETMNU_MSG_TEXT_MAPCHARTNOCUTNODELETE
'@w   `--> Ctrl+X does not run the command : mxMapShapesEventsWatch>Deleted, then mxMapShapes undoes the cut.
'@w        A cut made by Excel can be undone ; Shape.Cut called by code cannot, and is never used here
'@w > mmodCustomMenus>RCbCustomizedChartDelete : refused on a series, a point or the area of a map chart,
'@w   with the same message ; a title, a legend or labels are left to Excel
'@w > mmodCustomMenus>RCbCustomizedChartEditDataSource : on a map chart, MapeXlsm's editor (ufDataChoice) or
'@w   Excel's dialog, at the user's choice
'@w
'@w AT ACTIVATION
'@w > mxMaps>CheckDataSheetAgainstMap   (end of mxMaps>SetActiveMap, see 'workflow' 1.1)
'@w   |--> no data chosen, or the data sheet deleted (it has its own message) : nothing
'@w   |--> mxMapDataSheet>CompareWithMap = NONE : nothing
'@w   |--> the state already declined for this map (mxMapDataSheet>UsedDataState) : nothing
'@w   |--> STRUCTURE : MBX_USRWARNG_MSG_TEXT_DATASHEETSTRUCTURECHANGED - sent to "Data types and data"
'@w   `--> otherwise : MBX_USRWARNG_MSG_TEXT_DATASHEETCHANGED - Yes runs mxMap>UpdateDataAndDShapes ; No
'@w         keeps the state declined for the session
'@w
'@w WHERE IT BITES
'@w > the join is the raw SourceID, in the external ID space : a data sheet primed from one source
'@w   pairs with no other, and the failure is the visible refusal above - never a silently empty map
'@w > the data sheet lives in the user's workbook, not in a library : it travels with the map, and
'@w   deleting it is a case the ribbon guards rather than forbids
'@w > ufImportFormatting is unreachable : outside its own module, only comments name it. Nothing
'@w   instantiates it, nothing shows it, and it is in no customUI. It carries one i18n key and an .frx ;
'@w   it is kept as a shell, its wiring left for later


'@w#6. Maps / 6.32 Legends : nothing creates them on purpose
'@w   No entry point creates a legend. There is no "add a legend" command anywhere, and that is
'@w   the design : a legend exists because something it describes exists, and it is refreshed
'@w   by whatever changed that thing. What a legend is - its seven types, its source key, its
'@w   modes, its geometry - is 'conception' 1.08 ; this section is the list of triggers, which
'@w   is what a reader looking for "why did my legend change" needs.
'@w
'@w > every trigger of mxLegendShapes>UpdateAllLegendTypes
'@w   |--> mxDataShapes, once : a chart type changed (>ModifyDataShapesChartType). A new data-shape
'@w   |     type brings its legend type with it (mxMapsChartTypes, see 6.61)
'@w   `--> mxMap, three times : the first data choice (>InitDShpTypesDataDShapes, see 6.3), the data
'@w         applied (>ApplyDataToMap : the refresh ; a modification of the data types, after
'@w         mxDataShapes>ModifyDataShapes ; a modification of the groups, from
'@w         mxSectorsGroups>FinishGroupsModification, see 6.5), and >RelabelMap - the last one after
'@w         the label table is rebuilt (see 6.7)
'@w
'@w > mxLegendShapes>OnZonePositionChanged   (the legend zone moved or was re-laid)
'@w   |--> mmodCustomRibbon, three times : paper size, orientation and the re-layout button (see 6.8)
'@w   |--> mxMapLayout>LegendZonePosition (the Let) : the ribbon's legend position, >LgdZone of the
'@w   |     formatting screen, and mxMapBackupSheet>LoadSettingsMapLayout at load
'@w   `--> mxUfCtrlEventsHFormatting2, four times : a legend shown or hidden (>LgndVis, >ShpVisb_Click),
'@w         laid out again (>LgdRlyt) or moved in the order (>LgdOrdr)
'@w
'@w > mxLegendShapes>SetGraduatedScope(typeUID, unified)
'@w   (the only legend choice the user makes directly - mxUfCtrlEventsHFormatting2)
'@w   `--> one graduated legend for every series, or one per series : >IsUnifiedLegend answers
'@w         the question everywhere else
'@w
'@w > mxLegendShapes>SaveTableLegends / >LoadTableLegends
'@w   (persistence, from the backup - see 'conception' 2.06)
'@w   N.B. Visible is primed at load, not recomputed : a legend the user hid stays hidden
'@w        across a save and a reload (see 'conception' 1.08).
'@w
'@w WHERE IT BITES
'@w > a legend nobody asked for is not a bug : it appeared because its subject appeared. The
'@w   way to be rid of it is to hide it (ufShapesVisibility), or to remove what it describes
'@w > mxLegendShapes>DeleteAllLegendShapes exists, but no command calls it : it is the rollback
'@w   path, reached from mxMap>RollbackDShpTypesDataDShapes when the first data choice fails


'@w#6. Maps / 6.4 Save / Load a map
'@w SAVE  (distributed - "in-sync by construction", see 'conception' 2.06)
'@w   There is no single SaveMap : every edit persists its own block immediately via the matching
'@w   mxMapBackupSheet>SaveTable* / SaveFlags* / SaveSettings* (e.g. mxMapShapes>SaveMapShapesAttributesTable).
'@w   So the backup on the map sheet always mirrors the live map ; Load never has to reconcile.
'@w   A map saved grouped comes back ungrouped : grouping is an explicit act of the user.
'@w
'@w > mxAppEventsManager>coAppEvent_WorkbookBeforeSave
'@w   (any save of a workbook holding maps : Ctrl+S, Save, Save As, wb.Save by code)
'@w   |
'@w   |--> mxMapsSheets>NameCopiedMaps : a map the user copied and never activated since gets its codename
'@w   |--> Save As from the active workbook : Cancel = True ; >BeginSaveProtection ;
'@w   |     Application.Dialogs(xlDialogSaveAs).Show under cbSavingByCode ; >EndSaveProtection
'@w   |     whatever the answer (see 'conception' 4.12)
'@w   `--> otherwise >BeginSaveProtection : the active map's attributes table written
'@w         (mxMapShapes>SaveMapShapesAttributesTable) and its watcher suspended, when that map is in
'@w         the workbook saved ; mxMaps>SetWorkbookMapsProtection True, listing the sheets it protected
'@w         - each through mxMapsSheets>ProtectMapSheet (>AddMapDisclaimer), loaded or not, only when the
'@w         licence asks it (mxMapsLicence>MapsMustBeProtected) and the sheet is not protected yet
'@w > mxAppEventsManager>coAppEvent_WorkbookAfterSave
'@w   `--> >EndSaveProtection : mxMapsSheets>UnprotectSheet on the listed sheets only ; the watcher resumed
'@w         without a geometry refresh ; Saved set back after a successful save
'@w
'@w LOAD  (centralized)
'@w > mxMaps>LoadMap(sh)
'@w   (from mxMaps>SetActiveMap ; never while MapDrawingInProgress)
'@w   |
'@w   |--> mxMapsSheets>IsATemplateSheet : template sheet : exit (inert model) ; mxMaps>MapForSheet : already
'@w   |     loaded : returns the existing mxMap
'@w   |--> mxMaps>AddMap ; mxMapBackupSheet>HasMapBackup : no backup on a map sheet : mxMaps>RemoveMap and
'@w   |     exit (fresh template copy, creation in progress or aborted creation)
'@w   `--> ufProgressBar>UpdateProgressBar (0 to 10/10) : rebuilds the mxMap from its backup blocks, in order
'@w         |--> mxMap>LoadingInProgress = True : writes redundant with the loaded state are skipped (see 'conception' 4.09)
'@w         |==> mxMapBackupSheet>LoadSettingsMapSourceSettings ; >LoadFlagsProjectFlags (which delegates the
'@w         |     page setup to >LoadSettingsMapLayout) (see 'workflow' 2.4)
'@w         |--> mxMapFormatter>UnGroupShapes : if grouped, the flag persisted False (SaveFlagsGrouped)
'@w         |--> mxMapShapes>LoadMapShapesAttributesTable : the attributes table
'@w         |--> mxMapSourceSheet>InitSourceSectors ; mxSectors>Load ; mxSectorsGroups>Load if AreGroupsDefined
'@w         |--> mxMapLabels>Load : the label table read back - no library needed to display a drawn
'@w         |     map ; mxMap>MapLevels serves the view
'@w         |--> mxSectorShapes>Load (+ >LoadSectorsLayersCount)
'@w         |--> mxMapSourceSheet>InitSourceBackgroundShapes ; mxBackgroundShapes>Load
'@w         |--> mxMapBackupSheet>UfDataChoiceSaved > 0 (data shapes drawn)
'@w         |     |--> mxDataShapeTypes>Load ; mxData>Load ; mxSectorsGroups>CalculateAllValues if groups
'@w         |     |--> mxDataShapes>Load ; mxMap>InitDefaultColorsCount ; mxMapColoring>LoadSettingsForColoring
'@w         |     |--> mxGeoCodedShapes>LoadGCShapes : when they were drawn (AreGeocodedShapesDrawn)
'@w         |     `--> mxLegendShapes>LoadTableLegends : primes Visible (see 'conception' 1.08)
'@w         |    Else : mxMap>InitDefaultColorsCount ; mxMapColoring>InitSettingsForColoring
'@w         |--> mxMapShapes>Populate (the unified shapes collection) ; mxLayers>Load
'@w         |--> mxMap>LoadingInProgress = False ; Unload ufProgressBar ; ScreenUpdating restored
'@w         `==> mxMaps>NotifyStaleSourceIdentity : offers to refresh a stored source identity that no longer
'@w               describes reality - after the bar is gone, so that the dialog is not hidden (see 'workflow' 2.4)
'@w
'@w   N.B. On error mid-load, the half-loaded map is removed from the collection (mxMaps>RemoveMap - never
'@w        poison it) and the error is re-raised from the captured locals (see 'conception' 4.05).


'@w#6. Maps / 6.5 Modifying groups
'@w > mmodCustomRibbon>RCbGroupsModification
'@w   (a map with groups)
'@w   |
'@w   |--> mxMaps>MapsMaxGroupsCountForModifctn : more groups than the form has slots - ufGroupsAssignment
'@w   |     instead (below), unless the map has more top-level sectors than that form holds
'@w   |     (mxMaps>MapsMaxSectorsCountForGroupAssignment : MsgBox with both counts)
'@w   |--> New ufGroupsModification ; New mxUForm ; mxUForms>AddUForm : the form wrapped, registered in
'@w   |     ActiveMap>UForms, shown
'@w   |--> ufGroupsModification>UserForm_Activate : width follows the groups count ; adding offered while a
'@w   |     free slot remains ; one listbox per group filled with its sectors (labels sorted), one textbox
'@w   |     per group label ; mxUForm>RegisterControlsAsMxControl (handler mxUfCtrlEventsHGrpsModification)
'@w   |--> mxUfCtrlEventsHGrpsModification>LstMdfy_BeforeDropOrPaste / >AddGrps : the user drags sectors
'@w   |     between listboxes, renames groups, adds groups (AddGrps widens the form ; "-" restores the map's
'@w   |     groups after confirmation)
'@w   `--> mxUfCtrlEventsHGrpsModification>GrpsMdf : Unload fires ufGroupsModification>UserForm_QueryClose
'@w         (X or >CnclMdf : "no modification" message)
'@w         |--> mxSectorsGroups>ModifyGroups(listboxes, textboxes) : returns 1 to keep the form open
'@w         |    |--> MsgBox refusals : an added group with no sector, a group with sectors but no label ;
'@w         |    |     nothing changed : MsgBox, and the form closes
'@w         |    |--> both cases start alike : mxMapShapesEventsWatch>StopWatching (shapes are deleted and
'@w         |    |     renamed) ; >EraseGroupsKeysFromData - the group values leave Map>Data under the current
'@w         |    |     group keys ; >DeleteGroupsDataShapes - the groups' data shapes collected, then deleted
'@w         |    |     with their attribute rows in one batch
'@w         |    |--> existing groups changed (labels or members) : walked on a snapshot of their IDs, since
'@w         |    |     mxSectorsGroups>Rename re-adds at the end of the collection ; renamed to manual GroupIDs
'@w         |    |     (mxMapIDsHandler>MakeManualGroupGroupID) ; LabelStore = USERTYPED and the label from
'@w         |    |     >GroupLabelAfterModification - marked "modified" once, and only when the members changed
'@w         |    |     while the label was kept ; members rebuilt ; each sector's GroupID and GroupedID rewritten
'@w         |    |--> groups added : a new mxSectorsGroups built from the form (LabelStore = USERTYPED as well),
'@w         |    |     sectors reassigned ; >SetGroupsMembers, >LoadCalcSettings
'@w         |    |==> >FinishGroupsModification : the end both cases share
'@w         |    |    |--> >RenameSectorLevelObjects : the GroupID prefixes the ShapeUID of every sector-level
'@w         |    |    |     object, so all of them are renamed, in three steps - the plan ; the attributes table
'@w         |    |    |     (gpcTable>RenameRows : everything checked before anything is written) ; then the
'@w         |    |    |     objects, by batches that rebuild each collection (mxSectorShapes>RenameSectorShapes,
'@w         |    |    |     mxDataShapes>RenameDataShapes, mxDataSeriesCollection>RenameSeriesSet,
'@w         |    |    |     mxDataSeriesLabels>RenameLabels)
'@w         |    |    |--> >SaveToSheet, mxSectors>SaveToSheet ; mxMapLabels>RefreshGroups and >Save - the label
'@w         |    |    |     table follows the groups (a reused ID such as G01 would answer its former label) ;
'@w         |    |    |     mxMapBackupSheet>SaveFlagsProjectFlags
'@w         |    |    |--> >SetGroupsDimensions (the group boxes) ; >CalculateAllValues ;
'@w         |    |    |     mxDataShapes>CreateGroupsDataShapes - redrawn for every type and token
'@w         |    |    `--> mxMap>ApplyDataToMap : colors by group, every series rewritten, values and legends
'@w         |    |          refreshed, attributes table saved, shapes watch restarted
'@w         |    |--> MsgBox : groups modified
'@w         |    `==> on an error, the watch is restarted before the error is relayed
'@w         `--> mxUForm>ReleaseControls : the control sinks released, unless ModifyGroups kept the
'@w               form open ; the X and Cancel exits return before it
'@w   N.B. a modified group takes the USERTYPED label store : the source matrix knows no manual ID, and an
'@w        empty label breaks the customUI schema - Office then rejects the whole "by sector" menu without
'@w        a word. mmodCustomRibbon>OpenMenu raises on an empty label.
'@w
'@w > ufGroupsAssignment  (more groups than ufGroupsModification has slots)
'@w   |--> UserForm_Activate : one row per group (label textbox, Deactivate / Reactivate toggle, "+" below
'@w   |     the last row) and one row per top-level sector (its group in a list) ; a group without
'@w   |     top-level sector opens deactivated. The controls are built at run time and go through the
'@w   |     common interface (mxUfCtrlEventsHGrpsAssignment, container UFGRASGN)
'@w   |--> >AddGroupRow / >ToggleGroupRow / >RenameGroupRow : a renamed group shows at once in every
'@w   |     sector list
'@w   `--> UserForm_QueryClose > mxSectorsGroups>ApplyGroupsAssignment(group rows, sector -> row) : returns
'@w         1 to keep the form open
'@w         |--> MsgBox refusals, nothing changed : a sector in a deactivated row, a kept row without
'@w         |     label, an active row without sector, two kept rows with the same label
'@w         |--> the start ModifyGroups has : watch stopped, >EraseGroupsKeysFromData, >DeleteGroupsDataShapes
'@w         |--> in place : a former group keeps its GroupID ; an added row takes
'@w         |     mxMapIDsHandler>MakeFreeGroupID ; a relabeled row, or an active row whose members change,
'@w         |     takes the typed label (USERTYPED, >GroupLabelAfterModification) ; an untouched row keeps
'@w         |     its label source
'@w         |--> every sector follows the row of its top-level ancestor ; the out-of-group bucket is rebuilt
'@w         |     last when a sector falls in it, removed otherwise ; members rebuilt (>SetGroupsMembers)
'@w         `==> >FinishGroupsModification, as above
'@w   N.B. a deactivated row is an empty group (mxSectorsGroup>HasMembers) : no value, no data shape, no
'@w        legend line - the backup needs no "deactivated" flag.


'@w#6. Maps / 6.6 Formatting and reloading attributes
'@w   Three commands on one map, and a dependency between two of them : format it, snapshot
'@w   the formatting, reload part of the snapshot. The snapshot is what the reload reads, so
'@w   the second must have run before the third - and when it has not,
'@w   mxUfCtrlEventsHReloadShpAttribs>ApplyReload says so with a message rather than reloading
'@w   nothing. The first is independent of both.
'@w
'@w > mmodCustomRibbon>RCbShowUfFormatting
'@w   (data types must be chosen first ; one instance at a time)
'@w   |
'@w   |--> mxUForms>Exists ; New ufFormatting2 ; New mxUForm ; mxUForms>AddUForm : wrapped, registered in
'@w   |     ActiveMap>UForms, shown
'@w   |--> ufFormatting2>UserForm_Activate
'@w   |    |--> mxLayers>ReAnchorLayers ; mxMapsLocalizer>LocalizeForm
'@w   |    |--> ufFormatting2>DataTypesPagesVisibility / >MapComplexityPageVisibility /
'@w   |    |     >GeocodingButtonVisibility / >LevelPagesVisibility : pages shown by what the map carries ;
'@w   |    |     >InitGroupCalculationComboBoxes / >InitSectorsOrderListBoxes / >InitCLabelsCaptions
'@w   |    |--> mxUForm>PopulateControlsTable : first opening (UfFormattingSaved <= 0), from the form. Later
'@w   |    |     openings : mxMapBackupSheet>LoadUfControlsTableUfFrmtng ; mxUForm>ReloadPageControlsProperties
'@w   |    |     for the selected page, >MarkPageReloadPending for the others
'@w   |    |     N.B. a page is reloaded only when it is in the controls table : the page of a type added
'@w   |    |          since the last save keeps its defaults, like its controls
'@w   |    |     N.B. each series page lists its tokens (one page per data, one for the chart) :
'@w   |    |          mxUfCtrlEventsHFormatting2>AllLvls_Change and its twin mxUForm>ReloadPageControlsProperties
'@w   |    |          take DataShapeTypes(instance), never the type part, which two bar series share
'@w   |    |          (see 'conception' 1.04) ; so does the visibility box of a chart
'@w   |    |          page (>ShpVisb_Click, branch Containers : the chart's container token, not _barCht*)
'@w   |    `--> mxUForm>EventsEnabled = True ; mmodCustomRibbon>SetControlsEnabled False : ribbon controls
'@w   |          disabled while the form is open
'@w   |--> mxUfCtrlEventsBridge : hands each control event to
'@w   |     mxUfCtrlEventsHFormatting2>mxUfCtrlEventsHandlerI_HandleControlEvent, which routes it by control
'@w   |     type and event (Route*) to its action (see 'conception' 3.03)
'@w   `--> ufFormatting2>UserForm_QueryClose
'@w         |--> mxUForm>ReloadAllPendingPages ; >PopulateControlsTable ;
'@w         |     mxMapBackupSheet>SaveUfControlsTableUfFrmtng : pending reloads paid, controls table saved
'@w         |--> mxMapShapes>SaveMapShapesAttributesTable
'@w         `--> mxUForm>ReleaseControls : the control sinks released while the controls are still alive
'@w
'@w > mmodCustomRibbon>RCbSaveShapesAttributes
'@w   |
'@w   |--> mxMapShapes>SaveFormattingSnapshot : the attributes table cloned in memory - the formatting
'@w   |     snapshot - and the coloring settings (MapColoring.SettingsForColoring) at the same moment : the
'@w   |     sector colors are theirs, the coloring paints the shapes and never writes the table
'@w   `--> the Restore button follows (>RCbShowUfReloadShapesAttributesGetEnabled reads
'@w         mxMapShapes>HasFormattingSnapshot). The snapshot is dropped when the sheet is left
'@w         (mxMapShapes>ClearFormattingSnapshot)
'@w
'@w > mmodCustomRibbon>RCbShowUfReloadShapesAttributes
'@w   (selective reload ; greyed while no snapshot is held)
'@w   |
'@w   `--> ufReloadShapesAttributes>Show
'@w        |--> ufReloadShapesAttributes>UserForm_Activate : >BuildGrid - one row per shape family, one column
'@w        |     per category (>AddGridRow) ; the categories a family offers are declared
'@w        |     (mxMapShapes>ReloadableCategories) ; a cell with no effect shows a dot
'@w        |--> mxUfCtrlEventsHReloadShpAttribs>ToggleCells : a click on a row or a column header ticks or
'@w        |     unticks the whole row or column
'@w        |--> mxUfCtrlEventsHReloadShpAttribs>ApplyReload : no snapshot - MsgBox ; the ticked cells gathered
'@w        |     per row as a bitmask (mxMapShapes>CategoryBitOfFunction, see 'conception' 2.07)
'@w        |--> mxMapShapes>RestoreFormattingSnapshot(selection) : under LoadingInProgress, each family takes
'@w        |    |     its mask, matched on the type part and the serial (>FamilyMask : a mask beyond what the
'@w        |    |     family offers raises), then >MergeSnapshotAttributes and each shape's ReloadFormatting
'@w        |    `--> the sector fill never comes from the table : mxMapColoring>RestoreSettingsForColoring puts
'@w        |          the snapshot's coloring settings back (the same table, filled, not replaced : it knows its
'@w        |          backup block), then >ColorAllSectors False repaints without reclassifying - map and legends
'@w        |          agree
'@w        `--> mxMapShapes>SaveMapShapesAttributesTable ; the form unloaded
'@w   N.B. "Text format" reloads the format, never the text nor the value : TEXT, RAWVALUE and ISTEXTNUMERIC
'@w        are never restored. Geocoded objects have no Position column : the model holds no position
'@w        attribute for them.
'@w   N.B. a family is matched on the type part and the serial, never on the full token : the controls
'@w        (__sctClr_C01) and the shapes (_sctShp_S01) do not share one.

'@w#6. Maps / 6.61 Formatting a data shape : what an action actually does
'@w   6.6 is the plumbing of the formatting screen - opening it, wrapping it, its controls table, its
'@w   events bridge, its closing. This is the other half : what happens between a control event and a
'@w   shape changing on the map. The model of the chart families themselves is 'conception' 1.05, and
'@w   their default formatting 1.044 ; this section is the run-time path.
'@w   Every action lands in mxDataShapesFormatter, a class of thirty-five public Set* methods, all
'@w   built on one shape. It is reached as ParentMap.DataShapes.DataShapesFormatter. Its main caller is
'@w   mxUfCtrlEventsHFormatting2, the handler of ufFormatting2 (see 6.6) ; two shape events call it
'@w   too : mxDataChart>cpChart_Resize (>SetDShapesSize) and
'@w   mxMapShapes>cpMpShpsEventsWatch_ShapeItemOnAction (bubble scale, gap width, gap depth, overlap).
'@w
'@w THE ADDRESSING IS IN THE CONTROL NAME, AND THE VALUE IS IN THE CONTROL
'@w   The Set* methods the form calls take the caller control itself, not a value - so the control
'@w   carries both the target and the setting. >SetDShapesSize (token, height, width) and
'@w   >SetDShapesPosition (level, token) take values ; the gap width, overlap and bubble-scale methods
'@w   take a control or an Excel series, gap depth a series only. The same four steps repeat :
'@w > mxDataShapesFormatter>SetDShapesFontSize   (the pattern ; the other body methods are its twins)
'@w   |--> mxMapIDsHandler>GetDataShapeTypeTokenID(control name) : which data-shape type token
'@w   |--> mxMapIDsHandler>GetLvlFromID(control name) : which level - the two together are the
'@w   |     address (the interface token space of 'conception' 4.02)
'@w   |--> the setting is read from the control : oCallerCtrl.Value
'@w   `--> mxMapShapes>ByLevelAndTypeTokenID(level, token) gives the targets, and each one is asked
'@w         to change itself (mxDShp.SetFontSize) - polymorphic over the mxDataShape implementers,
'@w         so the formatter never knows whether it is holding a bar, a pie, a bubble or a label
'@w
'@w THREE SCOPES, EACH WITH ITS OWN ADDRESSING
'@w > the shape body : font size and color, line, fill, size, position. Address = level + token
'@w > the chart title : line, fill, font. Same address, applied to the chart's title object
'@w > the series and their labels : visibility, font, number format, percentage, name / legend /
'@w   value shown, fill, line, position, plus the geometry of a family - gap width, gap depth,
'@w   overlap, bubble scale
'@w   |--> here the address has two parts : >GetSeriesContainerID(control name) finds the data shape
'@w   |     that holds the series, and >GetDataShapeTypeTokenID(control name) the point token inside
'@w   |     it. The container is what ByLevelAndTypeTokenID selects ; the token picks the point
'@w   `--> the optional bAllSeries switch, passed True by the handler on the "all series" controls :
'@w         True walks every point of every series of the shape, False only the point whose token
'@w         matches. The two branches are written side by side on purpose - one of them is the
'@w         single-series case of the other
'@w
'@w ONE DIALOG FOR MANY TARGETS  (Excel's own, with the transparency)
'@w   A color action opens Excel's color dialog once, on the first target, and applies the answer to
'@w   every target it then walks (the formatter's private PickColorAndTransparency wrapper, then each
'@w   target's color and transparency). mxMapsDisplayUtils>PickColorAndTransparency :
'@w   |--> suspends the watcher ; shows the host shape if it is hidden (a hidden shape refuses Select) ;
'@w   |--> selects the target : the shape, or the chart element (ChartArea for a chart shape, a title, a
'@w   |     data label) after activating its chart ;
'@w   |--> CommandBars.ExecuteMso csMSO_FILLCOLORSDIALOG / csMSO_LINECOLORSDIALOG
'@w   |     (ObjectFillMoreColorsDialog / ObjectBorderOutlineColorMoreColorsDialog - idMso read in the quick
'@w   |     access toolbar and Excel.officeUI, never guessed) : no argument, no return, it blocks until
'@w   |     closed and writes on the selection ;
'@w   |--> reads color and transparency back ; False when nothing changed (Cancel and OK without change
'@w   |     are one) ; an automatic line reads a negative transparency, taken as 0 ;
'@w   `--> gives the selection back, hides the host again, resumes the watcher (ResumeWatching False).
'@w   The color procedures of mxDataShapesFormatter are functions (False = nothing chosen) ; a handler
'@w   ticks the visibility box only when something was chosen. A color or a transparency written on a
'@w   hidden element is ignored without error ; a transparency written on a data label's automatic fill
'@w   draws a black fill : the color first, it makes the fill real (mxDataSeriesLabel>
'@w   ApplyPreviousLabelFormatting).
'@w
'@w POSITION  (Positionner : PositnP / PositnV / PositnH / OffsetV / OffsetH, then SetPosn)
'@w > mxDataShapesFormatter>SetDShapesPosition >> mxDataShape>SetPosition per shape. The reference may be
'@w   another data shape : TestCircularityInPositions walks the chain (bounded by the combo's ListCount,
'@w   ends on any dead end) and refuses a loop back to the shape. A circle chart as the reference : the box
'@w   of its bubbles ('conception' 1.05). A chart without a position keeps its anchor point when laid out
'@w   again.
'@w
'@w THE TABLE THAT TIES AN EXCEL CHART TYPE TO THE MODEL
'@w > mxMapsChartTypes   (a Maps-level service, read-only, built once in Class_Initialize)
'@w   One row per supported XlChartType, carrying five things : the project's DataShapeType category
'@w   (see 'conception' 1.05), whether it is 3D, the legend type it implies, its i18n label key and the
'@w   ChartStyle Excel gives a new chart of the type. Everything that has to answer "what kind of
'@w   drawing is this chart" asks here, and nowhere else : >IsSupported, >GetDataShapeTypeCategory,
'@w   >GetLegendType, >GetLabelKey, >GetDefaultChartStyle, >GetSupportedChartTypes,
'@w   >GetChartTypesLabelsArray - the last one feeding the combo of ufDataChoice (see 6.3).
'@w   N.B. bubble and 3D bubble are one category, clustered column and 3D clustered column another,
'@w        pie, 3D pie and doughnut a third : the 3D flag is a property of the row, not a category of
'@w        its own. A legend follows the category - graduated for bubbles and bars, composition for
'@w        the pie family (see 'conception' 1.08).
'@w
'@w LABELS : WHAT THE ACTIONS SETTLED  (autonomous labels and sector labels)
'@w > width, automatic or manual (mxUfCtrlEventsHFormatting2>LbAWdth / >LbMWdth) : one formula, (n + 1) / 2,
'@w   for both kinds of label (mxDataShapeLabel>FormatTextWrapping), then the labels repositioned
'@w   (mxDataShapesFormatter>SetDShapesPosition)
'@w > percentage (>LblPcnt) : the digits and the percent switch are read once from their controls and
'@w   passed as values to every branch and to the legend (>PushLegendNumberFormat)
'@w > text shown (>TxtVisb) : sectors through >ApplySectorTextPart and the MainSct box, every other type
'@w   through mxMapFormatter>DisplayMapShapesText
'@w > visibility (>ShpVisb_Click) : sector labels by their generic type - one series per level ; an
'@w   autonomous label series by its own token, the page's - several series may share a level, and the
'@w   generic type hid them all. No shape carrying the token raises
'@w > the group calculation (>GrpCalc) writes the setting of the type's calculated tokens, then
'@w   mxSectorsGroups>RecalculateGroupValuesOfType repaints what the groups change ('conception' 1.02) ;
'@w   >RefreshLegendsOfControl redraws the type's legends but the class-bound ones, which ApplyColoring
'@w   has refreshed
'@w   N.B. mxMapColoring>ApplyColoring passes the fill visibility as bShowFill (ColorSectorsAsSectors) - it
'@w        went in as bCalculate : a hidden fill came back at every recoloring
'@w
'@w WHERE IT BITES
'@w > most of the formatter takes a control, so it can only be driven from the form. A future ribbon
'@w   button or a scripted formatting could not call those methods as they stand - each would need a
'@w   value overload, or an addressing object built from the control once (size, position, gap,
'@w   overlap and bubble scale already take values)
'@w > adding a chart type is a coherence landmine with eleven sites, listed in 'conception' 1.05.
'@w   mxMapsChartTypes is only the first of them, and forgetting one of the others gives a chart that
'@w   draws and a legend that does not, or the reverse
'@w > neither mxMapsDisplayUtils nor mxDataShapesFormatter appears in any other workflow, though
'@w   neither is reached only through this path : the coloring calls mxMapsDisplayUtils (OklchToRGB,
'@w   MaxChroma) and two shape events call the formatter (see the head of this section)


'@w#6. Maps / 6.62 Geocoded objects : drawing, replacing, deleting them
'@w   Three commands, all on the formatting screen, and they are the whole of it. Geocoded
'@w   objects are the only map objects that come from a sheet of coordinates rather than from
'@w   the map source, which is why they have their own page in ufFormatting2
'@w   (>GeocodingButtonVisibility) and their own drawn flag. What they are is 'conception' 1.06.
'@w
'@w > On a grouped map, first : mxUfCtrlEventsHFormatting2>UngroupMapForGeocoding
'@w   (called by all three commands)
'@w   `--> MBX_USRWARNG_MSG_TEXT_UNGROUPFORGEOCODING : ungroup now, or put the command off. The map stays
'@w         ungrouped afterwards - never an automatic ungroup / regroup around the command.
'@w         The three procedures of the model raise on a grouped map
'@w
'@w > 1. Point at a sheet of coordinates, then draw - mxUfCtrlEventsHFormatting2>GObjIns
'@w   |--> no sheet chosen : MBX_USRWARNG_MSG_TEXT_GEOCODEDSHAPESARRAY, then
'@w   |     MBX_USRWARNG_MSG_TEXT_NOTHINGDRAWN, and nothing is drawn
'@w   |==> mxGeoCodedShapes>IsValidGeocodedSource(codename) : the sheet is judged before any
'@w   |     drawing, and the warning it returns is itself an i18n key, so the refusal names
'@w   |     what is wrong with the sheet ; MBX_USRWARNG_MSG_TEXT_NOTHINGDRAWN follows it
'@w   |--> objects already drawn : MBX_USRWARNG_MSG_TEXT_REPLACEGEOCODEDSHAPES offers to replace them
'@w   |     (>DeleteAllObjects, then the drawing) ; >DrawAllGCShapes raises on a collection that is not
'@w   |     empty
'@w   |--> mxGeoCodedShapes>DrawAllGCShapes : True once every row is walked, even when no point lands
'@w   |    |     on the map (hidden side or off the drawn map : counted, MBX_USRWARNG_MSG_TEXT_GCSHAPESNOTPLACED) -
'@w   |    |     MBX_USRWARNG_MSG_TEXT_GEOCODINGDONE (vbInformation) ; False only on an empty sheet block,
'@w   |    |     MBX_USRWARNG_MSG_TEXT_NOTHINGDRAWN. A draw that finds nothing is no error
'@w   |    |--> each object is named like any map object (mxMapIDsHandler>MakeGCodedShapeID) : prefix,
'@w   |    |     separators, the serial on 4 digits = the row's rank, layer 300, level, suffix - so
'@w   |    |     HasIDAMapObjectPrefix accepts it and mxMapFormatter>GroupShapes takes it into the map
'@w   |    |     group. A sheet of more than 9 999 rows is refused before any drawing.
'@w   |    |--> on an error, the objects already placed are deleted before the error is relayed
'@w   |    |--> the run owns a progress window (mxMaps>ProgressOpen) unless a caller does : one line
'@w   |    |     per point, cancelled at its refresh like an error ; screen frozen for the loop, watcher
'@w   |    |     suspended for the whole run'@w   |    `--> the labels follow the box of the page (ChkBox_GObjLbl, unchecked by default) :
'@w   |          DrawAllGCShapes(bShowLabels) ; a hidden label goes to the model only, with the default
'@w   |          font (mxMapShapeText>InitHiddenTextAndFormatting) : the shape is never written
'@w   `--> mxGeoCodedShapes>AreGeocodedShapesDrawn, persisted in the project block
'@w         (mxMapBackupSheet) : it is what makes the load sequence read them back (see 6.4)
'@w
'@w > 2. Replace them after the map moved - mxUfCtrlEventsHFormatting2>GObjRep
'@w   `--> nothing drawn : nothing happens ; else mxGeoCodedShapes>ReplaceAllGCShapes : each object
'@w         reprojected from its latitude / longitude with a fresh mxGeoSheetTransform (the map as it
'@w         stands now), centred at its current size ; the geocoded block of the backup rewritten
'@w         (>SaveGCShapesTableToSheet), not the attributes table
'@w
'@w > 3. Delete them all - mxUfCtrlEventsHFormatting2>GObjDel
'@w   `--> confirmed first (MBX_USRWARNG_MSG_TEXT_DELETEGEOCODEDSHAPES), then
'@w         mxGeoCodedShapes>DeleteAllObjects : all or none, there is no per-object deletion
'@w         - one sweep and one Range deletion under the wait window (DELETINGINPROGRESS)
'@w
'@w > 4. Show or hide the labels - mxUfCtrlEventsHFormatting2>GObjLbl
'@w   `--> mxGeoCodedShapes>ShowLabels : every shape's text shown or hidden (DisplayText, its TextRange
'@w         bound again first), a shown label given the model's font, the attributes table saved -
'@w         a reloaded map keeps the state
'@w
'@w   N.B. the coordinates sheet is remembered by codename
'@w        (mxGeoCodedShapes>ObjectsCoordinatesSheetCodeName), not by name : renaming the sheet
'@w        does not lose it, deleting it does.
'@w   N.B. a geocoded object carries no SymbolID - they are identical ovals. The model has no
'@w        per-object symbol, and nothing in the formatting screen offers one.

'@w#6. Maps / 6.7 Changing the map language
'@w > mmodCustomRibbon>RCbMapLanguage
'@w   (the "map" dropdown : >RCbMapLanguageGetEnabled on a map sheet ; items from >ActiveMapLanguages, which calls mxMapsLocalizer>GetMapAvailableLanguages, none while a map is being drawn)
'@w   |
'@w   |--> a pick equal to the map's current language : nothing (no relabelling)
'@w   |--> mxMap>Language = the picked code
'@w   |--> mxMapBackupSheet>SaveSettingsMapLanguage : persisted in the project block of the backup (see 'conception' 2.06)
'@w   |--> mxMap>RelabelMap : a re-display - text always comes from the resolving accessors (see 'conception' 4.03)
'@w   |    |--> mxMapSourceSheet>InvalidateSourceArrays : the source's cached attribute arrays (their label
'@w   |    |     column is localized)
'@w   |    |==> mxMapLabels>Build (+ >Save) first : the label table is rebuilt before anything reads it.
'@w   |    |     The order matters : legends refreshed before it would read MapLevels in the
'@w   |    |     previous language (see 'conception' 4.03, CHANGING THE MAP LANGUAGE)
'@w   |    |--> mxMapShapeText>InitTextBuiltInParent (the TextRange is volatile) ; >InitText ; >DisplayText,
'@w   |    |     in the shown state (TextVisible) : every map shape
'@w   |    |--> the autonomous labels (mxDataShapeLabel) refitted to their new text (>FormatTextWrapping) and
'@w   |    |     recentred (>SetPosition), the watcher suspended
'@w   |    |--> mxLegendShapes>UpdateAllLegendTypes : legends
'@w   |    |--> mxDataChart>RefreshSeriesDataLabelsCaption : the data labels captions of every series that
'@w   |    |     shows some
'@w   |    `--> mxBackgroundShapes>DrawCreditsBox : the credits box, one of the add-in's words on the map
'@w   |          ('conception' 4.03, WHO ANSWERS WHAT)
'@w   `--> mmodCustomRibbon>InvalidateOneControl : the dropdown invalidated
'@w   N.B. the catalogue index is not invalidated here : it is built in the interface language ('workflow' 1.3).
'@w   N.B. the dropdown names each language by its endonym (mxMapsLocalizer>GetLanguageLabel) : the 19
'@w        languages of the libraries - Croatian on the full LCID (0x1A is shared with Serbian and Bosnian),
'@w        English as "English (US)" (1033) and "English (UK)" (2057), Czech and Romanian through ChrW
'@w        (letters outside cp1252), Greek and Bulgarian transliterated (dist/scripts/geodata/_common/translit.py).
'@w        dist/scripts/dev/audit_i18n_content.py checks that every LCID met has a name.
'@w   N.B. with its library closed, a source has no name and lists no language : >GetMapAvailableLanguages
'@w        then answers the map's own language alone, never an empty list.
'@w   N.B. the words the add-in writes on the map ('conception' 4.03, WHO ANSWERS WHAT : range "to",
'@w        generic titles, credits) are read in the map language from Localized_Strings. A map language
'@w        Localized_Strings does not cover falls back on US English, never on the interface language.


'@w#6. Maps / 6.8 Page layout
'@w   Six independent commands, in no order : paper size, orientation, legend position,
'@w   legend re-layout, Excel's own page-setup dialog, and grouping / ungrouping the map. The
'@w   first four re-lay the legend on their own, so none needs another to have run first ; the
'@w   dialog only brings the model in line with what was picked.
'@w
'@w > mmodCustomRibbon>RCbMapLayoutPaperSize
'@w   (formats : mxMapsPaperFormats>GetSupportedList)
'@w   |
'@w   |--> mxLegendShapes>OnZonePositionChanged : legends laid out again (>Layout), then saved (>SaveTableLegends)
'@w   `--> mxMapLayout>PaperSize (writes PageSetup.PaperSize) ; >SetPrintArea ; >SaveSettingsMapLayout
'@w
'@w > mmodCustomRibbon>RCbMapLayoutOrientation
'@w   |
'@w   |--> mxMapLayout>Orientation (writes PageSetup.Orientation)
'@w   |--> mxLegendShapes>OnZonePositionChanged ; mxMapFormatter>GroupShapes : regrouped when it was grouped
'@w   `--> mxMapLayout>SaveSettingsMapLayout ; mmodCustomRibbon>InvalidateOneControl
'@w
'@w > mmodCustomRibbon>RCbMapLayoutLegendPos
'@w   (left / right / top / bottom)
'@w   |
'@w   `--> mxMapLayout>LegendZonePosition ; >SetPrintArea ; >SaveSettingsMapLayout
'@w
'@w > mmodCustomRibbon>RCbMapLayoutLegendRelayout
'@w   |
'@w   `--> mxLegendShapes>OnZonePositionChanged : layout, then save
'@w
'@w > mmodCustomRibbon>RCbPageSetupDialog : Application>Dialogs(xlDialogPageSetup), Excel's own dialog
'@w   `--> on a map sheet, mxMapShapesEventsWatch>CheckPageSetupChange : a paper or orientation change
'@w         raises PageSetupChanged ; mxMapShapes>cpMpShpsEventsWatch_PageSetupChanged sets
'@w         mxMapLayout>PaperSize / >Orientation (an unsupported paper reverted, with a message) and
'@w         invalidates the layout controls - no legend re-layout, no print area, no save
'@w > mmodCustomRibbon>RCbGroupMap / >RCbUngroupMap   (group grMapGrouping)
'@w   |--> mxMap>Grouped read first : already in the state asked - a message, and nothing else
'@w   `--> otherwise mxMapFormatter>GroupShapes / >UnGroupShapes, then a message (title
'@w         MBX_USRWARNG_MSG_TITL_MAPGROUPING ; MBX_USRINFOS_MSG_TEXT_MAPGROUPED, _MAPUNGROUPED,
'@w         _MAPALREADYGROUPED, _MAPALREADYUNGROUPED). Ungrouping an ungrouped map leaves a hand-made
'@w         group as it is
'@w
'@w   N.B. none of these rescales the map ; the print area is computed on the shapes (see 'conception' 1.08).
'@w   N.B. a grouped map moved or resized by hand carries its group boxes along : see 6.10.


'@w#6. Maps / 6.9 Closing a workbook holding maps, deleting a map sheet
'@w   Two cases and their single release path : a workbook closing, or one sheet being deleted
'@w   - whatever deleted it. Both converge on mxMaps>RemoveMap, the only place a map of the
'@w   collection is released while the add-in runs (mxMaps>Clear does it at shutdown, 'workflow'
'@w   1.2), and the two middle entries are the roads that lead there rather than
'@w   commands of their own.
'@w
'@w > mxAppEventsManager>coAppEvent_WorkbookBeforeClose
'@w   (a user workbook closes ; the add-in itself exits)
'@w   |
'@w   |--> mxMapsLibraries>GuardShippedLibraryOnClose : a shipped library (User build) is marked saved
'@w   |     and closes as is - mmodCustomRibbon>DisplayMapeXlsmTab, and nothing else
'@w   |==> mxMapsTranslationAuthoring>GuardTranslationMatrixOnClose : an editing copy held by that workbook
'@w   |     is imported, discarded, or the closing cancelled (see 'workflow' 4.3)
'@w   |--> mxMaps>RememberAndHideSelectionPane : on its active sheet (see 'conception' 3.09)
'@w   |--> a workbook holding maps (mxAppEventsManager>WorkbookHasMaps), unsaved : MsgBox Yes / No / Cancel,
'@w   |    |     so that Excel's own prompt never shows
'@w   |    |--> Yes : mxMapShapes>SaveMapShapesAttributesTable (the active map) ;
'@w   |    |     mxMaps>SetWorkbookMapsProtection True ; Workbook.Save - its BeforeSave / AfterSave pair finds
'@w   |    |     nothing left to protect (see 'workflow' 6.4) ; mxMaps>RemoveAllWorkBookMaps
'@w   |    |--> No : Workbook.Saved = True ; mxMaps>RemoveAllWorkBookMaps
'@w   |    `--> Cancel : the closing cancelled, nothing released
'@w   |--> a workbook holding maps, already saved : the Yes branch without asking -
'@w   |     mxMapShapes>SaveMapShapesAttributesTable ; mxMaps>SetWorkbookMapsProtection True ;
'@w   |     Workbook.Save ; mxMaps>RemoveAllWorkBookMaps
'@w   `--> mmodCustomRibbon>DisplayMapeXlsmTab
'@w
'@w > mxMaps>RemoveAllWorkBookMaps(workbook) : mxMaps>RemoveMap for every map sheet (mxMapsSheets>IsAMapSheet,
'@w   mxMaps>MapForSheet) ; ActiveMap and TestingMap = Nothing
'@w
'@w > mxAppEventsManager>coAppEvent_SheetBeforeDelete
'@w   (a worksheet deleted, whatever deleted it)
'@w   |
'@w   |--> mxMaps>RemoveMap(mxMaps>MapForSheet) : Nothing for a sheet that bears no map
'@w   `--> mxMapsTranslationAuthoring>ReleaseDraftOnDelete : a matrix draft deleted by hand drops its
'@w         editing state
'@w
'@w > mmodCustomMenus>RCbCustomizedDelete(control, cancelDefault)
'@w   (Excel's own "Delete sheet", repurposed : <command idMso="SheetDelete"> in customUI14.xml - the
'@w   sheet-tab menu and the ribbon run it)
'@w   |--> no MapeXlsm sheet among the selected ones (mxMapsSheets>IsAMapeXlsmSheet) : cancelDefault
'@w   |     stays False, Excel deletes as usual
'@w   |--> several sheets selected, one of them a MapeXlsm sheet : refused,
'@w   |     MNU_SHEETMNU_MSG_TEXT_ONEMAPEXLSMSHEETATATIME
'@w   `--> one MapeXlsm sheet : cancelDefault = True ; mxMaps>CloseUFormsBeforeLeaving (a refusal stops
'@w         here) ; the deletion by sheet type (data, map, source or its matrix, processed source, lists,
'@w         any other) ; once deleted, mxMaps>RemoveOrphanMaps and mmodCustomRibbon>DisplayMapeXlsmTab
'@w
'@w > mxMaps>RemoveMap(map)
'@w   (the single release path)
'@w   |
'@w   |--> mxMaps>ActiveMap / >TestingMap = Nothing ; mxMapSourceSheet>ClearNewMapSelection : every reference
'@w   |     the collection holds dropped (the wizard wrapper's Parent and ParentMap included)
'@w   |--> ciMaps.Remove : by object identity - the collection is unkeyed, since codenames may repeat across
'@w   |     workbooks (mxMaps>MapForSheet matches the codename and the owning workbook)
'@w   `--> mxMap>ReleaseMap : mxMapShapesEventsWatch>ReleaseWatching first ; every container emptied ; every
'@w         upward link severed ; every reference nulled - the cycle breakers (see 'conception' 4.08)


'@w#6. Maps / 6.10 Interactivity : the shape watcher while a map is open
'@w   One service, with no workflow of its own : mxMapShapesEventsWatch runs under every other workflow
'@w   of this family, which cites it as a side effect of something else. This section gathers it, because
'@w   the invariant it carries is the one that bites hardest. The events model is in 'conception' 3.02.
'@w
'@w > the life of the watcher, and who holds it
'@w   |--> >StartWatching(sheet) : mxMaps>SetActiveMap, when a map becomes the active one
'@w   |     (see 1.1) ; it seeds the registry and returns - mxMaps>CheckDataSheetAgainstMap follows
'@w   |     it. The call that blocks until its form unloads is another one :
'@w   |     mxUfActiveControlWatcher>StartControlEventsWatching ('conception' 3.04)
'@w   |--> >StopWatching : the outgoing map, when the active map changes
'@w   |--> >ReleaseWatching : the teardown, from mxMap>ReleaseMap (see 1.2)
'@w   `--> >IsWatching answers whether it is live ; >MassSelectionSkipCount is how a selection
'@w         of many shapes avoids being treated as many selections
'@w
'@w > THE INVARIANT : suspend it around every programmatic manipulation of shapes
'@w   |--> >SuspendWatching / >ResumeWatching frame every block that moves, groups, deletes or
'@w   |     re-draws shapes. Callers : mxBackgroundShapes, mxDataChart,
'@w   |     mmodCustomRibbon>RCbSelectionHide and >RCbSelectionShow, and more
'@w   |--> >ResumeWatching takes bRefreshGeometryCaches, True by default : the caches the
'@w   |     watcher keeps are stale after a programmatic move, and resuming without refreshing
'@w   |     them makes the next user move look like a jump
'@w   `--> forgetting the suspension does not raise : the watcher simply reacts to the add-in's
'@w         own writes as if the user had made them
'@w
'@w > WHAT IT REFUSES, AND WHAT IT FOLLOWS
'@w   |--> a map shape moved or resized by hand : mxMapShapes>GeometryLocked says which shapes are locked ;
'@w   |     refused with a message, then Application.Undo. A Shape that carries a chart (HasChart) is
'@w   |     free : a chart member of a multiple selection arrives as a Shape, not as a ChartObject
'@w   |--> the map group moved or resized (bLocationOrSizeChanged on it) : mxMapShapes>FollowMapGroupBoxes
'@w   |     reads the former geometry in the watcher's caches, and mxSectorsGroups>FollowMapGeometry
'@w   |     carries every group box - what a group chart centres on - by the same translation and scale,
'@w   |     without reading the sectors nor ungrouping, then saves. Side effect : Excel's undo stack is
'@w   |     cleared after the map is moved
'@w   `--> a deletion made by the code, still in the registry, would look like the user's and be refused,
'@w         its Undo failing (#1004) : every path that deletes shapes resyncs the registry -
'@w         mxLegendShapes>Layout through >ResyncLegendShapes, a full StopWatching / StartWatching at the
'@w         end of mxMap>InitDShpTypesDataDShapes and of its rollback (6.3)
'@w
'@w > mmodCustomRibbon>RCbShapesEventsWatchOnAction   (dev build only : Developer tab, "Suspend shapes watch")
'@w   (a toggle ; >RCbShapesEventsWatchGetVisible answers ThisWorkbook>IsDevBuild, >RCbShapesEventsWatchGetPressed
'@w   its state)
'@w   |--> pressed : mbUserWatchSuspended = True, and nothing else - no suspension counter, no protection :
'@w   |     the shapes can be moved, added or deleted by hand. >coCmdBrs_OnUpdate reads the flag at every
'@w   |     tick (mmodCustomRibbon>UserWatchSuspended), so it survives the Stop / StartWatching cycles
'@w   `--> released : the flag down, and the active map's watch re-seeded (>StopWatching / >StartWatching),
'@w         whatever was done by hand meanwhile
'@w   N.B. the flag holds for the session, across maps : any other map re-seeds at its own activation
'@w        (StartWatching).
'@w
'@w > mxMapShapesEventsWatch>CheckPageSetupChange
'@w   (the page setup can change under the map without any event saying so - see 6.8)
'@w
'@w > mmodCustomRibbon>RCbSelectionHide / >RCbSelectionShow, >SelectShapes (unhide to select)
'@w   `--> mmodCustomRibbon>SetMapItemVisible per item : a map shape through the model (its visibility
'@w        cache follows, 'conception' 3.02), any other shape directly ; the credits box is not hidden
'@w        while the product mention is mandatory (twin of the watcher's refusal, 'conception' 4.12)


'@w#7. Dev tooling / 7.1 Build round trip
'@w   Five steps in order, enforced by nothing but the files : each one reads what the
'@w   previous one wrote, and running them out of order builds from a stale seed. The first
'@w   entry is not a procedure - it is the document that says what the round trip requires.
'@w
'@w > read first. dist/BUILDING.md   (the round trip ; Windows, trusted VBA project access, PowerShell 5.1)
'@w   working .xlam --[MakeXlsmSeed]--> MapeXlsmSeed_vX.XX.xlsm --[BuildAddin]--> MapeXlsm_vX.XX[_dev].xlam
'@w   (the User build also writes MapeXlsm_vX.XX.zip, the release : see dist/BUILDING.md, "Release flow")
'@w
'@w > 1. xdevBuildAddIn>MakeXlsmSeed
'@w   (run from the working .xlam)
'@w   |
'@w   |--> xdevBuildAddIn>TrustOK ; >ReadVersionFile / >WriteVersionFile : version prompted (default :
'@w   |     dist\VERSION) and written back
'@w   |--> xdevBuildAddIn>BackupAndRefreshSrc ; >ExportModulesTo : src backed up then emptied, every module
'@w   |     re-exported
'@w   |--> xdevBuildAddIn>ExtractRibbon : the ribbon XML extracted from a temporary copy of the .xlam
'@w   |     (PowerShell)
'@w   |--> Workbooks.Add : a fresh workbook - project renamed ; >CopyReferences (by GUID) ;
'@w   |     >CommentThisWorkbookInto (ThisWorkbook code commented in) ; >ImportBuildModule ;
'@w   |     >CopySheetsWithCodenames (codenames forced)
'@w   `--> SaveAs .xlsm : the seed ; close the working .xlam afterwards, unless a fork is intended
'@w
'@w > 2. xdevBuildAddIn>BuildAddinUser / >BuildAddinDev
'@w   (run from the seed)
'@w   |
'@w   `--> xdevBuildAddIn>BuildAddin(bDev)
'@w        |--> xdevBuildAddIn>SeedVersion : version from the seed file name
'@w        |--> xdevBuildAddIn>StampLibraryVersion : the version written into MxLibTech!A4 of the two root
'@w        |     libraries (Sources, References) - cell formatted Text before the write, written only when it
'@w        |     differs (a rebuild at the same version leaves the file and its date) ; reused when already open
'@w        |--> dev : >ArchiveLibraryFile - the PRODUCT and REFERENCE libraries archived when they changed
'@w        |--> ThisWorkbook.SaveCopyAs, Workbooks.Open : a copy of the seed opened (the seed stays intact) ;
'@w        |     >EnsureReferences : references checked, missing ones offered
'@w        |--> xdevBuildAddIn>RemoveCodeModules ; >ImportSrcModules (the User build skips xdev*) ;
'@w        |     >UncommentThisWorkbook ; >StampBuild (below) ; IsAddin = True ; SaveAs .xlam outside dist ;
'@w        |     the temporary copy deleted
'@w        |--> xdevBuildAddIn>StampBuild : custom document properties of the .xlam - MapeXlsmVersion,
'@w        |    |     MapeXlsmBuild (DEV / USER, read by ThisWorkbook>IsDevBuild), the SHA-256 of both
'@w        |    |     libraries, taken after StampLibraryVersion, and in the User build only
'@w        |    |     MapeXlsmReleaseDate (the day of the build, read by ThisWorkbook>ReleaseDate)
'@w        |    |--> xdevBuildAddIn>CleanPackage : dist\scripts\build\clean-package.ps1 - author, folder, printer and
'@w        |    |     account taken out of both libraries before the hashes, and of the seed and the built .xlam
'@w        |    `--> xdevBuildAddIn>LibraryHash : dist\scripts\build\hash-file.ps1 (Get-FileHash) - the module is
'@w        |          self-contained and cannot call fmodCryptoFunctions, which verifies the same hash
'@w        |--> xdevBuildAddIn>RunPS (inject tool) : the ribbon injected into the closed .xlam
'@w        |--> xdevBuildAddIn>SmokeTestAddin : the .xlam opened, key modules (>HasComponent) and ThisWorkbook
'@w        |     checked, a full compile forced
'@w        |--> xdevBuildAddIn>PackageRelease : User build - build\MapeXlsm_vX.XX.zip, staged in a temp folder :
'@w        |     INSTALL.txt, and a folder MapeXlsm holding MapeXlsm.xlam (unversioned name : an update overwrites
'@w        |     it in place), both libraries, INSTALL.txt, LICENSE, NOTICE (dist\) ; never
'@w        |     MapeXlsm_MySources.xlsx ; dist\scripts\build\zip-folder.ps1
'@w        `--> xdevBuildAddIn>PromoteDevBuild : dev - the build promoted to the working add-in, the previous one
'@w              archived ; not while that add-in is open (>FileLocked)
'@w
'@w > 3. xdevBuildAddIn>ExportSrc : re-export only, the previous src backed up. As in step 1, the blank lines
'@w   an import adds at the top of the forms and of ThisWorkbook are removed from the files
'@w   (>StripBlankLinesAfterHeader)
'@w
'@w > 4. xdevBuildAddIn>xdevCheckSeedFresh : from the working .xlam - >DriftThisWorkbook / >DriftSheets /
'@w   >DriftRefs compare the seed's ThisWorkbook, sheets and references (not cell contents)
'@w   N.B. xdevBuildAddIn is self-contained : it imports src, so it can neither call nor compile against it
'@w        (see 'conception' 4.11).


'@w#7. Dev tooling / 7.2 Scripted source import
'@w   Four steps in order : declare the sources, point the build at a library, build them, and
'@w   seed the groups matrix of the ones that need it. The order is enforced by the data - the
'@w   builder reads the arg sheet, and it writes into whatever library the role names.
'@w
'@w > 1. xdevImportSVG>InitArgSheet : the arg sheet, one row per source to build (columns : see 'conception' 2.05)
'@w
'@w > 2. xdevImportSVG>SetTargetLibraryToProduct / >SetTargetLibraryToUser : mxMapsLibraries>TargetRole for the
'@w   next imports (optional)
'@w
'@w > 3. xdevImportSVG>BuildSourcesFromArgSheet
'@w   (the first row ticked "Build? = x" : one source at a time, a single TestingMap)
'@w   |
'@w   |--> mxMapsLibraries>CopySheetToActiveWorkbook (MAPSOURCE template) : a blank source sheet, named after
'@w   |     the target
'@w   |--> mxMapSourceSheet>SetSettingsMapLabel / >SetSettingsMapLanguage / >SetSettingsGroupsAreStatic /
'@w   |     >SetSettingsDefaultPaperFormat / >SetSettingsDefaultPaperOrientation / >SetSettingsMapTaxonomyID :
'@w   |     the settings of ufAddNewMapSource, written from the row (xdevImportSVG>ArgLangLCID, >ArgBool,
'@w   |     >ArgPaperSize, >ArgOrientation) ; the map language is a short code, or SrcLang written as is
'@w   |--> xdevImportSVG>BuildSourceFromGeoJson : mapshaper runs, the import fills the source table and its
'@w   |     settings (projection, credits, translations, overlays, group field, code spaces - see 'conception' 2.04 / 2.05)
'@w   |    `--> xdevImportSVG>CheckMapshaperVersion first : the mapshaper on the PATH must be the version the
'@w   |          sources are rebuilt with (0.7.51), or the build stops before it runs
'@w   |==> mxMapSourceSheet>ControlNewMapSourceSheet (on a new mxMaps>TestingMap) : the ribbon's control - a
'@w   |     failure stops here, the checks have reported (see 'workflow' 3.1)
'@w   |==> mxMapSourceSheet>TestMapDrawing(10) : the ribbon's test drawing, limited to 10 shapes
'@w   |     (see 'workflow' 3.1)
'@w   `--> Cells (Build column) = "ok" : importing into the library stays manual
'@w         (mxMapSourceSheet>FinalizeMapSource, 'workflow' 3.2)
'@w
'@w > 4. xdevImportSVG>SeedGroupsMatrixFromTsv(tsv, [matrix codename]) : once the groups matrix exists
'@w   (mxMapsGroupsListSheet>CreateGroupsMatrixSheet, 'workflow' 5.1), its three group columns filled
'@w   from a TSV keyed by SourceID ; a sector the file omits stays out of group
'@w

'@w#7. Dev tooling / 7.3 Editing the localized strings
'@w   Two steps, and the second exists only while the first is pending : its button is shown
'@w   by >RCbFinalizeLocalizedStringsGetVisible, which asks
'@w   mxMapsLocalizer>IsLocalizedStringsBeingEdited. Here the ribbon does hold the sequence.
'@w
'@w > 1. mmodCustomRibbon>RCbShowLocalizedStrings
'@w   (dev build only : >RCbShowLocalizedStringsGetVisible)
'@w   |
'@w   |--> mxMaps>CloseUFormsBeforeLeaving : the copy shown leaves the current sheet ; a refusal stops here
'@w   |--> mxMapsLocalizer>ShowLocalizedStringsForEditing
'@w   |    |--> mxMapsSheets>SheetExistsByName : already being edited (the sheet in the visible workbook) -
'@w   |    |     raises
'@w   |    |--> mxMapsSheets>CopySheetTo : the add-in's Localized_Strings sheet copied into the visible
'@w   |    |     workbook, made visible and activated
'@w   |    `--> MsgBox : editing message
'@w   `--> mmodCustomRibbon>DisplayMapeXlsmTab : the Finalize button appears
'@w
'@w > 2. mmodCustomRibbon>RCbFinalizeLocalizedStrings
'@w   (dev build, while the copy is edited : >RCbFinalizeLocalizedStringsGetVisible, mxMapsLocalizer>IsLocalizedStringsBeingEdited)
'@w   |
'@w   |--> mxMapsLocalizer>FinalizeLocalizedStrings
'@w   |    |--> mxMapsLocalizer>DuplicateLocalizedStringsHeader : a duplicate column header is reported
'@w   |    |     and the finalization stops there
'@w   |    |--> mxMapsSheets>ReplaceSheetContents : the add-in's sheet takes the copy's content, its identity
'@w   |    |     kept ; mxMapsSheets>DeleteSheet : the copy deleted
'@w   |    |--> mxMapsLocalizer>LoadLocalizedStringsTable : the table reloaded
'@w   |    `--> mxMapsSheets>SaveAddIn : the .xlam saved (dev build only : the button is dev-only, and
'@w   |          ThisWorkbook>IsSavable refuses any save in the User build)
'@w   `--> mmodCustomRibbon>InvalidateRibbon
'@w   N.B. a form key with no literal in the code is reached by construction (mxMapsLocalizer>LocalizeForm) :
'@w        never purge one on a grep (see 'conception' 4.03).


'@w#7. Dev tooling / 7.4 Authoring the code-spaces registry and the code lists
'@w   Nothing in the add-in writes these sheets : mxMapsCodeSpacesSheet exposes 16 public readers and
'@w   no writer, mxMapsCodeListsSheet 8. They ship in the reference library, and authoring them is a
'@w   dev act, done here. What they are, and every rule they obey, is in 'conception' 1.023 for the
'@w   registry, 1.024 for the sectors types and 1.025 for the lists ; this section gives the order of
'@w   the gestures, and what refuses what.
'@w   N.B. that read-only holds in the User build only : the reference library opens read-only there
'@w        (mxMapsLibrary>OpensReadOnly, the role read from a technical sheet by >InitFromFile) ; the
'@w        dev build, where this authoring happens, opens it writable, and mxMapsLibraries>SaveLibrary
'@w       has no role guard.
'@w
'@w > 1. Declare the space : Maps_CodeSpaces, edited by hand in the reference library
'@w   |--> the token follows the naming convention of 'conception' 1.023 ; the MX- prefix only where
'@w   |     the authority publishes no code of that shape
'@w   |--> the lengths are the provider's real ones : they are what DetectCodeSpaces pre-filters on,
'@w   |     and what source control 17 measures every code against
'@w   |--> the parent is the space the codes nest in by definition (NUTS Ln in Ln-1, French municipality
'@w   |     in department), never what one source happens to stack
'@w   `--> mxMapsCodeSpacesSheet>LoadReferenceSheets validates the whole sheet at the first read and fails
'@w         loud, error 825 ('conception' 1.023 ; the refusals are the loader's contract, 'workflow'
'@w         7.5) ; >ClearCache after editing by hand
'@w
'@w > 2. Declare what it codes : Maps_SectorsTypes, in the same workbook
'@w   |--> the territory is a class-1 taxonomy node, so it must exist in the taxonomy first -
'@w   |     mxMapsTaxonomySheet>NodeExists refuses otherwise
'@w   `--> the order column drives the display inside one territory, coarse to fine ; the spaces
'@w         column lists the spaces coding that type, most usual first
'@w
'@w > 3. Translate the types : Maps_SectorsTypes_i18n, text types SectorsTypeLabel and
'@w   SectorsTypeUnitLabel (which store answers which question : see 'conception' 4.03). Code-space
'@w   names are not translated : mxMapsCodeSpacesSheet>GetCodeSpaceLabel falls back on the native label
'@w
'@w > 4. Add the code list by hand, in the reference library : in the issuer's sheet when it exists,
'@w   otherwise a new sheet codenamed Code*, its issuer in B2 ; the space added to B6, its rows in D:I,
'@w   its names in the language columns (layout : 'conception' 1.025) ; a code that existed and no
'@w   longer does stays, with its end date
'@w   `--> dist/scripts/geodata/_common/codelists.py reads one list back, through the B6 declaration and never
'@w         by a sheet name. It is the twin of mxMapsCodeListsSheet>BuildIndex / >ReadSheet : the
'@w         three move together, and 'conception' 1.025 with them
'@w
'@w > 5. Check it from the add-in
'@w   |--> mxMapsCodeListsSheet>ClearCache when the add-in has already read the lists
'@w   |--> >BuildIndex, then >ReadSheet at the first question, fail loud on the whole family of
'@w   |     malformed sheets (listed in 'conception' 1.025)
'@w   `--> xdevProjectObjectsTests>xdevProbeCodeSpaces replays the dictionary, >xdevProbeCodeLists
'@w         the lists, and >xdevProbeDetectCodeSpaces the detection on one source
'@w
'@w WHERE IT BITES
'@w > ufSourceCodeSpaces (modal) asks the declaration of a source that declares none, one editable
'@w   combo per level - not a closed list : the typed value is written as it
'@w   stands, only the separators being refused there
'@w > source control 17 (mxMapSourceSheet>ControlNewMapSourceSheet, mxMapsCodeSpacesSheet>UnknownCodeSpacesOf)
'@w   then refuses a space the dictionary
'@w   lacks : a mistyped space pairs with nothing, and nothing else
'@w   would ever say why
'@w > a source declaring nothing passes : it pairs with no groups list, and the question comes back
'@w   at the next control
'@w   N.B. mxMapsLibraries>Discover orders the libraries user, then product, then reference, and
'@w        >SheetByCodeName returns the first match ; a user library holding a sheet codenamed
'@w        MapsCodeSpaces does not shadow the registry : mxMapsCodeSpacesSheet>CodeSpacesSheet asks
'@w        mxMapsLibraries>RequiredSheetByCodeName for the reference role, which then raises.
'@w   N.B. two spaces almost the same never meet : the pairing is an equality of strings
'@w        ('conception' 1.023).


'@w#7. Dev tooling / 7.5 Authoring the sectors types
'@w   Same regime as 7.4 : nothing in the add-in writes Maps_SectorsTypes. What a sectors type is,
'@w   and every rule it obeys, is 'conception' 1.024 ; the level title it feeds is 'conception' 4.03.
'@w   This section is the construction.
'@w
'@w > 1. Research a country
'@w   |--> the official and coded kinds of unit, coarsest to finest, with the sources consulted ; labels
'@w   |     and spaces by 'conception' 1.024
'@w   |--> nothing is invented : an unverified value stays empty and is noted as a doubt
'@w   `--> the requests sent to a web service carry no personal data, the User-Agent included
'@w
'@w > 2. The rows of Maps_SectorsTypes and Maps_SectorsTypes_i18n
'@w   |--> a new space is declared in Maps_CodeSpaces first ('workflow' 7.4)
'@w   |--> one row per type : the key computed from the label, the territory, the order without a gap, the
'@w   |     spaces from the most usual one
'@w   |--> two rows per type in Maps_SectorsTypes_i18n (SectorsTypeLabel, SectorsTypeUnitLabel), one
'@w   |     column per content language ; Bulgarian and Greek through _common/translit.py
'@w   `--> every text cell is written in "@" format : Excel interprets the rest
'@w
'@w > 3. Check it from the add-in : mxMapsCodeSpacesSheet>ClearCache, then
'@w   xdevProjectObjectsTests>xdevProbeCodeSpaces
'@w   `==> mxMapsCodeSpacesSheet>LoadReferenceSheets refuses the whole dictionary at the least breach :
'@w         numeric lengths with 1 <= min <= max <= peIDS_SCTSHP_IDLNGTH_SOURCE_MAX, a parent known and
'@w         not itself, at least one space per type, each known and cited once
'@w
'@w THE MERGE SCRIPT
'@w > build_location_types.py merges a research by country, a frozen base and the decisions taken on them
'@w   into both sheets. It is kept outside the repository, with its inputs, in _archives_dev/_references
'@w   lineage : its paths are to be set before a replay, and a change made by hand in the library is
'@w   carried into it as a decision, or the next replay undoes it
'@w


'@w#7. Dev tooling / 7.6 Issuing a licence
'@w   The add-in only verifies. Issuing happens here, and it is the asymmetry of RSA that decides the
'@w   whole workflow : verifying uses the public exponent 65537 - 16 squarings and one multiplication,
'@w   which VBA can do - while signing uses the private exponent, 2048 bits long, thousands of modular
'@w   multiplications, absurd in VBA and three lines in Python. That is why RSA was chosen over Ed25519
'@w   and ECDSA, heavy on both sides. The same script later moves behind the payment provider's
'@w   webhook : the issuing logic does not change, only who calls it.
'@w   N.B. mxMapsLicence is the single seam : everything the regime changes asks it, and nothing else
'@w        reads the licence file.
'@w   N.B. what the regime is - release coverage, the two settings a licence unlocks, the three
'@w        layers of defence and the design of the verifier - is 'conception' 4.12. This section is
'@w        the issuing chain only.
'@w
'@w   THE PRIVATE KEY NEVER ENTERS THE REPOSITORY
'@w   dist/scripts/dev/mx_licence_issue.py enforces it both ways : >_refuse_inside_repo compares the key path
'@w   against the project root and exits on a match, for reading as for writing. Its home is
'@w   %APPDATA%\MapeXlsm_keys\licence_private.pem, outside any tree git can see.
'@w
'@w > 1. keygen - once, and once only
'@w   |--> refuses an existing key unless --force : overwriting it would invalidate every licence
'@w   |     already issued, and the refusal names exactly that
'@w   |--> RSA-2048, public exponent 65537, PKCS8 PEM, chmod 600 where the platform allows it
'@w   `--> prints the public modulus already formatted as the VBA constant to paste into
'@w         mxMapsLicence (csPUBKEY_MODULUS_B64, base64 cut into continuation lines). The public key
'@w         verifies, it cannot sign : it is published without risk
'@w   N.B. back the private key up. Losing it means no new licence can ever be issued, and the only
'@w        way out is a new key, hence a new add-in version, hence every sold licence broken.
'@w
'@w > 2. issue --name --until [--seats] [--type COMMERCIAL|INSTITUTIONAL|TRIAL] [--kid] [--out]
'@w   |--> the payload is a field list joined by the project splitters, in a fixed order :
'@w   |     V, KID, TYPE, NAME, SEATS, UPDATES_UNTIL. That set is the contract - the field names are
'@w   |     signed, so adding one after the first licence is sold invalidates every licence already
'@w   |     issued. mxMapsLicence>ParsePayload reads exactly this set
'@w   |--> --until is mandatory and checked as a real YYYY-MM-DD date : no licence leaves without the
'@w   |     date that bounds the releases it covers. For a TRIAL, that date is the end of the evaluation
'@w   |--> the payload bytes are UTF-8, and the signature covers those bytes
'@w   `--> the code is two base64 parts joined by a dot, JWT-style : b64(payload) "." b64(signature),
'@w         hence pure ASCII in transit. A code crosses a mail client, a clipboard and a VBA textbox,
'@w         each free to re-encode it, and an accented licensee name would have three chances to
'@w         change encoding and break the signature. VBA decodes part 1 and gets back exactly the
'@w         bytes that were signed ; only the name is decoded, and only to be shown
'@w
'@w > 3. verify --code : the Python twin of the VBA path, to tell an issuing fault from a reading one
'@w
'@w > 4. vectors : the test data for the staged VBA self-test
'@w   |--> the recipe is staged on purpose, each stage an oracle for the next : base64, then SHA-256
'@w   |     including the multi-block case, then modexp on a schoolbook RSA, then s^e mod n compared to
'@w   |     the 509 exact hexadecimal characters - which validates the whole bignum at one stroke -
'@w   |     and finally the refusals (tampered payload, tampered signature, wrong size)
'@w   |--> the runner is fmodCryptoFunctions>xdevTestCryptoAll, results in the Immediate window. It sits
'@w   |     under `#If mxDEBUG`, with the vectors : they live nowhere else, hardcoded
'@w   `--> the vectors carry their own development key. They do not depend on the key in mxMapsLicence,
'@w         and never have to be regenerated with it. Never run `vectors` on the production key : the
'@w         code it prints is signed, hence a valid licence, and this module is published
'@w
'@w WHAT THE ADD-IN DOES WITH THE CODE
'@w > ufLicence : a form of action, and a deliberate departure from the collector rule - every gesture
'@w   there is atomic (paste and activate, tick the mention, tick the protection), so nothing waits
'@w   for a validation. Ribbon entry : mmodCustomRibbon>RCbShowLicence
'@w   |--> >RefreshState paints every control from mxMapsLicence : the code box is always enabled (a
'@w   |     first code, a renewal, a trial), the settings frame under a paid licence, the mention box
'@w   |     while >ProductMentionIsMandatory answers False
'@w   `--> mxMapsLicence>InstallLicence(code)
'@w         |--> every blank is removed - CR, LF, tab, space, ChrW(&HA0) and ChrW(&H202F) (no-break and narrow
'@w         |     no-break spaces) : a code is Base64 and one dot, and a mail client may cut it with any of them
'@w         |==> >VerifyAndParse : base64-decodes both parts, then
'@w         |     fmodCryptoFunctions>fmodCrypto_VerifyRsaSha256 (RSA-2048 / SHA-256 / PKCS#1 v1.5, pure
'@w         |     VBA, no reference, no CNG, Mac-compatible), then >ParsePayload. A failure fills
'@w         |     LastError (>RefuseCode : one localized sentence for the user, the technical detail in the
'@w         |     Immediate window) and returns False - it never raises, the user having just typed something
'@w         |--> a trial code is refused over a paid licence : license.dat holds one code only
'@w         |--> the cleaned code is written to %APPDATA%\MapeXlsm\license.dat (>LicenceFilePath ;
'@w         |     empty on Mac, and InstallLicence says so rather than failing blind)
'@w         `--> >Refresh, and the answer is >IsValid - the file is re-read and re-verified, never
'@w               trusted because it was just written
'@w   N.B. >DebugForceValid exists for development. It is a property of the model, not of the file :
'@w        nothing on disk ever grants anything. It carries no UPDATES_UNTIL, so it always covers.
'@w
'@w WHAT A LICENCE CHANGES  (and nothing else does)
'@w > mxMapsLicence>ShowsProductMention : mxBackgroundShapes>ComposeCreditsText adds the product
'@w   mention whenever it answers True - always while the mention is mandatory, otherwise as the
'@w   licensee set it. The personal-use line follows >IsValid alone : a trial puts "evaluation until" its
'@w   date there instead, and a paid licence of any type lifts it,
'@w   even one that no longer covers this release, because that line says "no licence answers for
'@w   this copy"
'@w > mxMapsLicence>ProductMentionIsMandatory : the three refusals on the credits box - its deletion,
'@w   its hiding by the selection pane, its hiding by the ribbon - and the disabled mention box of
'@w   ufLicence
'@w > mxMapsLicence>MapsMustBeProtected : mxMapsSheets>ProtectMapSheet returns at once when it is False. The
'@w   protection is the main defence precisely because it is written in the file : a map opens without
'@w   the add-in, and there is then no watcher, no refusal and no reassertion - only what the file
'@w   carries. Release coverage does not reach it
'@w > mxMapsLicence>Describe names the regime in every case, valid licence or not : a copy with no code
'@w   runs under the personal-use terms of the MapeXlsm License. When the licence does not cover this
'@w   release, it adds a second line (PJT_MAPSLICN_MSG_TEXT_RELEASENOTCOVERED) that gives the release
'@w   date and UPDATES_UNTIL. >LabelKeyOfType maps each enum member to its key and raises on a member
'@w   it does not cover
'@w
'@w WHERE IT BITES
'@w > the public key in mxMapsLicence is the production key, in place since December 2026. It must not
'@w   change once a licence is sold : no licence issued with the former key would verify any more
'@w > the TYPE tokens are part of the signed contract : COMMERCIAL, INSTITUTIONAL and TRIAL may still be
'@w   renamed before the first sale, never after - a licence carrying an unknown token is refused, so
'@w   release 0.994 and the earlier ones refuse a TRIAL code
'@w > the dev build stamps no release date, so it always reads as covered. To exercise release
'@w   coverage there : add MapeXlsmReleaseDate by hand in the Immediate window (Type:=4, a string,
'@w   later than the licence's UPDATES_UNTIL), paste a code issued with an earlier --until, and delete
'@w   the property before any save of the dev .xlam
'@w > a key generated from the shell of a packaged application lands in that application's virtualized
'@w   AppData, invisible from any other process : run keygen from an ordinary terminal
'@w > three silent VBA traps of the verifier : CLng("&Hb5c0") reads a 16-bit
'@w   literal and yields -19008, which falsifies every SHA-256 without a word ; an array
'@w   cannot be assigned to a fixed-size array ; and Dir$ hides hidden entries by default, which
'@w   AppData is - hence a MkDir on an existing folder and error 75

'@w#7. Dev tooling / 7.7 Rebuilding the map sources from the repository
'@w   Every source of the product library is rebuilt from public data by the scripts of
'@w   dist/scripts/geodata, whose README.md is the operating manual : fetch the raw data, run the
'@w   preparation chains, import each source through the arg workbook. The repository holds the
'@w   recipes and the libraries ; the data live outside it, under a geodata root. A new provider
'@w   follows 'workflow' 7.8.
'@w   N.B. the root is the MAPEXLSM_GEODATA variable, otherwise the first folder holding
'@w        "2. Raw geodata sources", or a _geodata folder holding it, above the workbook or the script
'@w        that looks for it. The folder names are a contract : dist/scripts/geodata/_common/paths.py
'@w        declares them, xdevImportSVG>GeodataRoot repeats them
'@w
'@w > 1. python fetch.py - the raw data, from sources.tsv
'@w   |--> one row per raw file or archive : a stable URL (a tag, never a moving branch), its version,
'@w   |     its licence and its SHA-256 ; a file whose hash differs raises
'@w   |--> a download behind a licence form is named with its page : the file dropped into
'@w   |     "1. Geodata Zips" is checked and extracted on the next run
'@w   `--> an archive extracts only its useful subfolder, under the name paths.py declares
'@w
'@w > 2. python run_all.py [chain ...] - the preparation chains, raw files to GeoJSON
'@w   |--> one folder per chain, <provider>_<territory>, holding prep_<chain>.py ; the logic shared by
'@w   |     several chains lives in _common
'@w   |--> run_all.py declares what each chain reads : DEPENDS (other chains), RAW_INPUTS (raw
'@w   |     folders) ; an undeclared chain, or a declaration without its folder, raises
'@w   |--> mapshaper is called by _common/mapshaper.py only, which checks its version (0.7.51) : another
'@w   |     version moves vertices and inner points, and the outputs are no longer identical
'@w   |--> a code missing from the official list is recoded in the chain, the raw source never altered :
'@w   |     Natural Earth's ADM0_A3 codes become ISO 3166-1 alpha-3 (ne_iso_recode.py) ; a unit that ISO
'@w   |     does not code (Northern Cyprus, Somaliland) becomes one more part of its host country, both
'@w   |     outlines still drawn
'@w   `--> nesting is verified, never assumed : the EuroGlobalMap chains join each polygon to the NUTS
'@w         point it contains, and raise when a code serves two polygons or a point falls outside
'@w
'@w > 3. Import - one row of MapeXlsm_SourcesBuild.xlsx (see 'workflow' 7.2 and 'conception' 2.05)
'@w   |--> the row carries what the GeoJSON does not : credits, licence, vintage, the mapshaper
'@w   |     arguments, the codename of its source ; its paths start from the geodata root
'@w   `--> the workbook is closed without saving after a build : the built sheets do not belong in it
'@w
'@w > 4. python lineage.py - LINEAGE.md and MapeXlsm_SourcesBuild.tsv
'@w   |--> one line per source of the product library, read by codename : its chains, its raw
'@w   |     datasets and its status (automatic, manual download, frozen)
'@w   |==> a library source with no arg row raises unless it is declared frozen (the two Wikimedia
'@w   |     sources, whose outlines were converted by hand from an SVG) ; an arg row naming another sheet
'@w   |     or an unknown codename raises ; a row with no codename is a source not imported yet
'@w   `--> MapeXlsm_SourcesBuild.tsv is the arg sheet as text, for diffs
'@w
'@w THE NAMES
'@w   A sheet name is assembled from tokens, and the same tokens in lower case name the chain, its
'@w   script and its files : S_<PROVIDER>_<CONTENT>_<TERRITORY>_<PROJECTION> for a source, T_ and the
'@w   same stem for its matrix, G_ and GT_ for a groups list ; prep_<chain>.py, <chain>_<role>.geojson.
'@w   The provider codes live in Maps_Providers, the content tokens in the Level Token column of
'@w   Maps_CodeSpaces ; xdevImportSVG>CheckSourceSheetName refuses a name that breaks the grammar.
'@w   The name is never an identity : the codename is.
'@w
'@w WHERE IT BITES
'@w > no manual retouch of a source sheet after its import : a fix goes into the chain or the arg row.
'@w   A mechanical gap between a library source and its rebuild (codes renamed, parts merged, sectors
'@w   replaced) is applied in place by a one-shot dev script, which keeps the codename, the description
'@w   and the matrix ; the proof is a cell-by-cell comparison with the rebuilt sheet
'@w > several scales of one territory : the finest level plus a groups list. Levels inside one source
'@w   are kept for prefix-nested codes (NUTS, ISO 3166-2) : the import needs IDs unique across levels
'@w > the sources of IGN, the French mapping agency, are rebuilt from the raw shapefiles, one level per
'@w   row, their simplification tuned on the vertex counts : equivalent to the library, not identical to
'@w   the byte

'@w#7. Dev tooling / 7.8 Adding a provider
'@w   A new provider brings two things the product does not hold yet : a geometry, which a preparation
'@w   chain turns into a map source, and codes, which a code list of the reference library declares.
'@w   The reference data come first, because the chain and the import check against them. Italy is
'@w   the worked example : provider ISTAT (its statistics institute), chain istat26_ita, source
'@w   S_ISTAT26_UTS_ITA_LAEA, code list Codes_Istat, groups lists G_ISTAT26_UTS-REG_ITA and
'@w   G_ISTAT26_UTS-RIP_ITA.
'@w
'@w > 1. The reference library - Maps_Providers and Maps_CodeSpaces, typed by hand
'@w   |--> Maps_Providers gives the provider its code (8 characters at most, no "_") and its roles,
'@w   |     Geometry and/or Codes : xdevImportSVG>CheckSourceSheetName refuses a source sheet whose
'@w   |     provider lacks the Geometry role
'@w   `--> Maps_CodeSpaces gives each code space its lengths, its parent space, its Level Token (the
'@w         content token of the sheet names) and its provider (see 'workflow' 7.4)
'@w
'@w > 2. The code list - one Codes_<issuer> sheet of the reference library (see 'conception' 1.025)
'@w   |--> the sheet holds every space its issuer publishes, declares them in B6 and takes a codename
'@w   |     Code<nnnn> ; every cell is text, since a code is no number
'@w   |--> its language columns hold official names only : a toponym is not translated and falls back on
'@w   |     the native label, and an official bilingual label is split into its two languages
'@w   |--> a script beside the downloaded files writes the sheet, which nobody types ; the add-in reads
'@w   |     it whole at the first question about one of its spaces, once
'@w   |     a session
'@w   `--> mxMapsCodeListsSheet>ClearCache, then xdevProjectObjectsTests>xdevProbeCodeLists : the new
'@w         spaces answer "list"
'@w
'@w > 3. The raw data - fetch.py and sources.tsv (see 'workflow' 7.7)
'@w   |--> the raw folder takes the name of the archive it comes from ; paths.py declares it
'@w   |     (<NAME>_DIR) and fetch.py counts it among the folders it may write
'@w   `--> sources.tsv takes one row per archive member the chains read : the stable URL, the SHA-256
'@w         of the archive, the version and the licence ; fetch.py extracts the member at any depth
'@w
'@w > 4. The chain - <provider><yy>_<territory>/prep_<chain>.py
'@w   |--> the chain pads the codes to the lengths of their space and checks them against the code list
'@w   |     both ways : every code of the list is drawn, every code drawn is in the list, and the parent
'@w   |     of each unit is its parent in the list ; a gap raises
'@w   |--> the chain simplifies the geometry, in the projection of the source : the Simplify column of
'@w   |     the arg row stays empty
'@w   |--> the LAND overlay is drawn over the sectors : the chain erases the country from the
'@w   |     neighbouring countries of another provider, and takes the foreign enclaves from the holes of
'@w   |     the country before the simplification
'@w   |--> the upper scales become groups lists : the chain writes one TSV per list, keyed by SourceID,
'@w   |     with the group labels of the code list
'@w   `--> run_all.py declares the chain in DEPENDS and RAW_INPUTS
'@w
'@w > 5. The arg row - MapeXlsm_SourcesBuild.xlsx
'@w   |--> the label and the level names are written in the language of the source, the one the map
'@w   |     language column gives : they become the native texts of the source sheet and of its matrix
'@w   |--> the CodeSpaces column declares the code space of each level
'@w   `--> the codename of the imported source goes back into the row : lineage.py raises on a library
'@w         source with no row
'@w
'@w > 6. The import - xdevImportSVG>SetTargetLibraryToProduct, then the ribbon's Import ('workflow' 7.2)
'@w   |--> the control, the test drawing and the move into the product library follow 'workflow' 3.1
'@w   |     and 3.2
'@w   `--> the translation matrix T_ takes its native column in the language of the source, then the
'@w         decor rows, the label, the description, the projection and the licence in every content
'@w         language, 2057 following the spelling of 1033 ; a sector whose code the list holds gets no Row
'@w
'@w > 7. The groups lists - one per upper scale ('workflow' 5.1 and 5.2)
'@w   |--> ufAddNewGroupsMatrix takes the source, its level, the PARTITION mode, a title in the language
'@w   |     of the source (mxMapsLocalizer>ContentLanguages) and the code space of the groups
'@w   |--> xdevImportSVG>SeedGroupsMatrixFromTsv fills the group columns from the TSV of the chain
'@w   |--> the control passes, "Add to my library" generates the list ; the list is renamed G_<stem>
'@w   |     before its translation matrix is created, so that the matrix is named GT_<stem>
'@w   `--> the matrix GT_ gives the title in every content language
'@w
'@w > 8. The proofs and the notices
'@w   |--> lineage.py lists the source as automatic
'@w   |--> the chain, replayed on an empty geodata root (MAPEXLSM_GEODATA) from the archives alone,
'@w   |     gives outputs identical to the byte
'@w   |--> NOTICE names the provider under the map data and its code list under the reference data,
'@w   |     with the credit its licence requires and, when the licence asks it, the changes made
'@w   `--> dist/scripts/dev/audit_i18n_content.py declares the new spaces and lists in SPACE_POLICY and
'@w         OBJECT_POLICY ; an undeclared one is listed as to be decided
'@w
'@w WHERE IT BITES
'@w > ufAddNewMapSource and ufAddNewGroupsMatrix offer the content languages, never the interface
'@w   languages of Localized_Strings : a source is written in the language of its territory
'@w > a groups list labels its sheet in the interface language : a tool reads it by position, never
'@w   by its labels
'@w > the simplification drops the small holes : an enclave of a few hundred metres (the Vatican) is
'@w   taken from the outline before it, and the drawing keeps it, above the smallest piece it draws
'@w > the drawing fills the holes of a sector (mxMapsSvgPaths>DropContainedSubPaths) : an exclave of
'@w   another sector inside it is checked at the test drawing

