Attribute VB_Name = "AutoDrawing"
Option Explicit

' =====================================================================
'  AutoDrawing - SolidWorks 2025 drawing automation (parts only)
'
'  Run with a saved part (.SLDPRT) active. Creates a drawing from the
'  default drawing template, applying a sheet format (border + title
'  block) by default when the template has none: primary orthographic +
'  projected Top/Right + Isometric, auto-scaled to a standard scale,
'  spaced out on a 2x2 grid from the views' real outlines, and centered;
'  dimensions inserted (model dims when available, else drawing
'  autodimension), filtered and auto-arranged, then re-spaced and the
'  scale shrunk or grown until the sheet is well filled. Part custom
'  properties copied; saved as <PartName>.SLDDRW beside the part.
'
'  !!! ALL SolidWorks API lengths are METERS, regardless of document
'  !!! units. Inch config values below are converted at the boundary
'  !!! via InchesToMeters(). Never pass raw inches to the API.
' =====================================================================

' ------------------------------ CONFIG -------------------------------
' Full path to a .drwdot drawing template. Blank = the system default
' template (System Options > Default Templates).
Private Const TEMPLATE_OVERRIDE As String = ""

' Full path to a .slddrt sheet format (border + title block). Blank =
' auto-resolve: keep whatever the template already has, else pick the
' matching standard format (e.g. "b - landscape.slddrt") from SolidWorks
' File Locations > Sheet Formats.
'
' Why this exists: stock Drawing.DRWDOT does NOT embed a title block.
' File > New shows a Sheet Format/Size dialog; the API skips that dialog,
' so without an explicit .slddrt you get a blank sheet.
Private Const SHEET_FORMAT_OVERRIDE As String = ""

' False (recommended): keep the template's own sheet size, so its title
' block stays in the right place. True: force the sheet to ANSI B
' (17 x 11 in) regardless of template - only sensible if the template's
' sheet format is already B-size.
Private Const FORCE_PAPER_B As Boolean = False

' Sheet layout, in inches of paper.
Private Const MARGIN_IN As Double = 0.5          ' left / right / top margin
Private Const MARGIN_BOTTOM_IN As Double = 2#    ' larger, to clear the title block
Private Const GAP_IN As Double = 1#              ' gap between adjacent views

' After placement (and again once dimensions exist), snap the views onto
' the 2x2 grid using their ACTUAL outlines - dimensions included - so
' neighboring views end up exactly GAP_IN apart and can never overlap,
' even when the bbox-estimate placement was off.
Private Const SPACE_OUT_VIEWS As Boolean = True

' Isometric view: False = hidden lines removed (recommended for prints),
' True = shaded with edges.
Private Const ISO_SHADED As Boolean = False
' Extra scale on the iso view relative to sheet scale (1 = same scale).
Private Const ISO_SCALE_FACTOR As Double = 1#

' What to do if <PartName>.SLDDRW already exists:
' 0 = ask, 1 = overwrite silently, 2 = skip saving (leave drawing open).
Private Const OVERWRITE_MODE As Long = 0

' ANSI-preferred sheet scales, largest to smallest. The largest scale
' that still fits the sheet is chosen; clamped to the ends of the list.
Private Const PREFERRED_SCALES As String = _
    "32:1,16:1,10:1,8:1,5:1,4:1,2:1,1:1,1:2,1:4,1:8,1:16,1:32,1:64"

' Part custom properties copied to the drawing (drawing-level, so
' $PRP:/$PRPSHEET: title-block links and PDM searches resolve).
Private Const PROP_MAP As String = _
    "PartNumber,Description,Revision,Material,Weight,DrawnBy,DrawnDate"

' Force drawing length units to inches even if the template is metric.
' Uses linear-unit prefs only (not swUnitSystem) so the template's
' dimension style / detailing properties are left intact.
Private Const FORCE_INCH_UNITS As Boolean = True

' Primary orthographic orientation for the drawing's "Front" slot:
' 0 = always model *Front / *Top / *Right (legacy)
' 1 = largest face of the bounding box becomes the primary view (default)
' 2 = freeze the part's current model orientation as primary (temp named
'     view), with layout sizing still from the best-face bbox estimate
Private Const ORIENT_MODE As Long = 1

' When the part has no importable model dimensions, create reference
' dimensions with DrawingDoc::AutoDimension on each orthographic view.
' False = leave the drawing undimensioned if model import finds nothing.
Private Const AUTODIM_FALLBACK As Boolean = True

' If the part is plate-like (thinnest/longest <= this ratio), autodim
' uses ordinate schemes instead of baseline - cleaner for flats.
Private Const PLATE_ASPECT_RATIO As Double = 0.25
Private Const AUTODIM_ORDINATE_PLATES As Boolean = True

' Drop / thin out low-value dimensions after insert/autodim.
Private Const FILTER_DIMS As Boolean = True
' Delete linear/radial/diameter dims smaller than this (inches).
Private Const MIN_DIM_IN As Double = 0.05
' Values within this tolerance (inches) count as duplicates across views.
Private Const DIM_VALUE_TOL_IN As Double = 0.001
' After filters, keep at most this many dims per orthographic view
' (largest by absolute value). 0 = no cap.
Private Const MAX_DIMS_PER_VIEW As Long = 12

' After dims are inserted (model or autodim), run Tools > Align >
' Auto Arrange Dimensions per orthographic view. Spacing is the gap
' between stacked parallel dimensions, in inches of paper.
Private Const ARRANGE_DIMS As Boolean = True
Private Const ARRANGE_SPACING_IN As Double = 0.375

' After arrange, if view+dim outlines spill past margins, step down the
' preferred scale list and re-center until they fit (or scale is min).
Private Const FIT_AFTER_DIMS As Boolean = True

' And the reverse: the first-pass scale comes from conservative bbox
' estimates (the iso reserves its full 3D diagonal), which can leave the
' sheet half empty. When everything fits with room to spare, climb the
' preferred-scale list using the views' REAL outlines and settle one
' step below overflow. Requires FIT_AFTER_DIMS.
Private Const GROW_SCALE_TO_FIT As Boolean = True
' ---------------------------- END CONFIG -----------------------------

Private Const IN_TO_M As Double = 0.0254
Private Const ORIENT_TEMP_VIEW As String = "_AutoDrawing_Primary"

' View index order used throughout: 0=Front, 1=Top, 2=Right, 3=Iso
Private Const VI_FRONT As Long = 0
Private Const VI_TOP As Long = 1
Private Const VI_RIGHT As Long = 2
Private Const VI_ISO As Long = 3

Public Sub Main()
    Dim stepName As String
    Dim usedTempView As Boolean
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swPart As SldWorks.PartDoc
    usedTempView = False
    On Error GoTo ErrHandler

    stepName = "connecting to SolidWorks"
    Set swApp = Application.SldWorks

    ' --- Validate the active document -------------------------------
    stepName = "validating the active document"
    If Not ValidateActivePart(swApp, swModel, swPart) Then Exit Sub

    Dim partPath As String
    partPath = swModel.GetPathName

    ' --- Part extents (meters) --------------------------------------
    stepName = "reading the part bounding box"
    Dim pW As Double, pH As Double, pD As Double
    If Not GetPartExtents(swPart, pW, pH, pD) Then
        MsgBox "Could not compute the part's bounding box (is the part empty?).", _
               vbExclamation, "AutoDrawing"
        Exit Sub
    End If
    Dim pDiag As Double
    pDiag = Sqr(pW * pW + pH * pH + pD * pD)   ' conservative iso footprint

    ' --- Orientation / layout footprint -----------------------------
    stepName = "resolving view orientation"
    Dim primaryName As String, orientLabel As String
    Dim fW As Double, fH As Double, tW As Double, tH As Double
    Dim rW As Double, rH As Double
    ResolveOrientation swModel, pW, pH, pD, primaryName, orientLabel, _
                       fW, fH, tW, tH, rW, rH, usedTempView

    Dim isPlate As Boolean
    isPlate = IsPlateLike(pW, pH, pD)

    ' --- Template ----------------------------------------------------
    stepName = "locating the drawing template"
    Dim tplPath As String
    tplPath = GetTemplatePath(swApp)
    If Len(tplPath) = 0 Then
        MsgBox "No drawing template found." & vbCrLf & vbCrLf & _
               "Set one under System Options > Default Templates, or set " & _
               "TEMPLATE_OVERRIDE at the top of this macro.", _
               vbExclamation, "AutoDrawing"
        Exit Sub
    End If

    ' --- New drawing --------------------------------------------------
    stepName = "creating the drawing document"
    Dim swDrawModel As SldWorks.ModelDoc2
    Dim swDraw As SldWorks.DrawingDoc
    ' When the .drwdot embeds a sheet format, SW takes paper size from the
    ' format and ignores these args. They only matter for format-less
    ' templates - B is a safe fallback. Do NOT pass UserDefined 0x0; that
    ' yields a zero-size sheet and aborts setup. FORCE_PAPER_B is applied
    ' later in SetupSheet if you really want to override the template.
    Set swDrawModel = swApp.NewDocument(tplPath, swDwgPaperBsize, _
                                        InchesToMeters(17#), InchesToMeters(11#))
    If swDrawModel Is Nothing Then
        CleanupTempView swModel, usedTempView
        MsgBox "Failed to create a drawing from template:" & vbCrLf & tplPath, _
               vbExclamation, "AutoDrawing"
        Exit Sub
    End If
    Set swDraw = swDrawModel

    If FORCE_INCH_UNITS Then
        ApplyInchUnits swDrawModel
    End If

    ' --- Sheet size, scale, format, third angle -----------------------
    stepName = "setting up the sheet"
    Dim sheetW As Double, sheetH As Double
    Dim scaleNum As Double, scaleDen As Double
    Dim setupErr As String, sheetFmtUsed As String, setupDiag As String
    If Not SetupSheet(swApp, swDraw, fW, fH, tW, tH, rW, rH, pDiag, _
                      sheetW, sheetH, scaleNum, scaleDen, _
                      sheetFmtUsed, setupDiag, setupErr) Then
        CleanupTempView swModel, usedTempView
        If Len(setupErr) = 0 Then setupErr = "Unknown sheet setup failure."
        MsgBox setupErr & vbCrLf & vbCrLf & "Template:" & vbCrLf & tplPath, _
               vbExclamation, "AutoDrawing"
        Exit Sub
    End If
    Dim sc As Double
    sc = scaleNum / scaleDen

    ' --- Place views --------------------------------------------------
    stepName = "placing views"
    Dim pts(3, 1) As Double
    ComputeViewCenters fW, fH, tW, tH, rW, rH, pDiag, sc, sheetW, sheetH, pts

    Dim vViews(3) As SldWorks.View
    Dim failedView As String
    If Not PlaceViews(swDraw, swDrawModel, partPath, primaryName, pts, _
                      vViews, failedView) Then
        CleanupTempView swModel, usedTempView
        MsgBox "Failed to place the " & failedView & " drawing view.", _
               vbExclamation, "AutoDrawing"
        Exit Sub
    End If
    CleanupTempView swModel, usedTempView
    SetIsoDisplay vViews(VI_ISO), sc

    stepName = "spacing and centering views"
    If SPACE_OUT_VIEWS Then SpaceOutViews vViews
    CenterViewsPass swDrawModel, vViews, sheetW, sheetH

    ' --- Dimensions ---------------------------------------------------
    stepName = "rebuilding before dimensions"
    swDrawModel.EditRebuild3

    stepName = "inserting model dimensions"
    Dim dimCount As Long
    Dim dimSource As String
    dimCount = InsertDims(swDraw, swDrawModel, vViews, isPlate, dimSource)

    Dim filteredOut As Long
    filteredOut = 0
    If FILTER_DIMS And dimCount > 0 Then
        stepName = "filtering dimensions"
        filteredOut = FilterDims(swDraw, swDrawModel, vViews)
        dimCount = CountDimsOnViews(vViews)
    End If

    If ARRANGE_DIMS And dimCount > 0 Then
        stepName = "arranging dimensions"
        ArrangeDims swDraw, swDrawModel, vViews
    End If

    If FIT_AFTER_DIMS Then
        stepName = "fitting sheet after dimensions"
        FitAfterDimensions swDraw, swDrawModel, vViews, sheetW, sheetH, _
                           scaleNum, scaleDen
        sc = scaleNum / scaleDen
    ElseIf SPACE_OUT_VIEWS Then
        stepName = "spacing views after dimensions"
        swDrawModel.EditRebuild3
        SpaceOutViews vViews
        CenterViewsPass swDrawModel, vViews, sheetW, sheetH
    End If

    ' --- Custom properties / title block ------------------------------
    stepName = "copying custom properties"
    Dim missingProps As String
    Dim propCount As Long
    propCount = CopyCustomProps(swModel, swDrawModel, missingProps)

    ' --- Rebuild, save ------------------------------------------------
    stepName = "saving the drawing"
    swDrawModel.EditRebuild3
    swDrawModel.ViewZoomtofit2

    Dim targetPath As String
    targetPath = BuildDrawingPath(partPath)

    Dim saveMsg As String
    Dim saved As Boolean
    saved = SaveDrawing(swDrawModel, targetPath, saveMsg)

    ' --- Summary ------------------------------------------------------
    ' Read the scale back off the sheet - if it disagrees with what was
    ' requested, say so loudly instead of reporting the wish as fact.
    Dim sheetScaleTxt As String
    sheetScaleTxt = CStr(scaleNum) & ":" & CStr(scaleDen)
    Dim endN As Double, endD As Double
    If GetSheetScale(swDraw.GetCurrentSheet, endN, endD) Then
        If Abs(endN / endD - scaleNum / scaleDen) > 0.000001 Then
            sheetScaleTxt = sheetScaleTxt & " requested - BUT SHEET REPORTS " & _
                            CStr(endN) & ":" & CStr(endD)
        End If
    End If

    Dim msg As String
    msg = "Drawing created for:" & vbCrLf & partPath & vbCrLf & vbCrLf & _
          "Orientation: " & orientLabel & vbCrLf & _
          "Sheet scale: " & sheetScaleTxt & vbCrLf & _
          "Dimensions: " & CStr(dimCount) & " (" & dimSource & ")"
    If filteredOut > 0 Then
        msg = msg & vbCrLf & "Filtered out: " & CStr(filteredOut)
    End If
    If dimCount = 0 Then
        msg = msg & vbCrLf & "(none - model empty and autodim failed)"
    End If
    msg = msg & vbCrLf & "Properties copied: " & CStr(propCount)
    If Len(missingProps) > 0 Then
        msg = msg & vbCrLf & "Missing part properties: " & missingProps
    End If
    If Len(sheetFmtUsed) > 0 Then
        msg = msg & vbCrLf & "Sheet format: " & sheetFmtUsed
    Else
        msg = msg & vbCrLf & _
              "Sheet format: NONE FOUND - no title block on this sheet. " & _
              "Set SHEET_FORMAT_OVERRIDE to your .slddrt."
    End If
    msg = msg & vbCrLf & "Template: " & tplPath
    If Len(setupDiag) > 0 Then
        msg = msg & vbCrLf & vbCrLf & "--- Sheet diagnostics ---" & vbCrLf & setupDiag
    End If
    msg = msg & vbCrLf & vbCrLf & saveMsg & vbCrLf & vbCrLf & _
          "Review dimension placement - some manual cleanup is expected."
    MsgBox msg, IIf(saved, vbInformation, vbExclamation), "AutoDrawing"
    Exit Sub

ErrHandler:
    On Error Resume Next
    CleanupTempView swModel, usedTempView
    On Error GoTo 0
    MsgBox "AutoDrawing failed while " & stepName & "." & vbCrLf & vbCrLf & _
           "Error " & CStr(Err.Number) & ": " & Err.Description, _
           vbCritical, "AutoDrawing"
End Sub

' ---------------------------------------------------------------------
' Validation: active doc exists, is a part, and has been saved to disk.
' ---------------------------------------------------------------------
Private Function ValidateActivePart(swApp As SldWorks.SldWorks, _
                                    ByRef swModel As SldWorks.ModelDoc2, _
                                    ByRef swPart As SldWorks.PartDoc) As Boolean
    ValidateActivePart = False
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then
        MsgBox "No document is open. Open a part (.SLDPRT) and re-run.", _
               vbExclamation, "AutoDrawing"
        Exit Function
    End If
    If swModel.GetType <> swDocPART Then
        MsgBox "The active document is not a part. Open a part (.SLDPRT) and re-run.", _
               vbExclamation, "AutoDrawing"
        Exit Function
    End If
    If Len(swModel.GetPathName) = 0 Then
        MsgBox "Save the part first - the drawing is saved next to the part file.", _
               vbExclamation, "AutoDrawing"
        Exit Function
    End If
    Set swPart = swModel
    ValidateActivePart = True
End Function

' ---------------------------------------------------------------------
' Template resolution: override constant, else system default.
' ---------------------------------------------------------------------
Private Function GetTemplatePath(swApp As SldWorks.SldWorks) As String
    If Len(TEMPLATE_OVERRIDE) > 0 Then
        If Len(Dir$(TEMPLATE_OVERRIDE)) > 0 Then
            GetTemplatePath = TEMPLATE_OVERRIDE
            Exit Function
        End If
    End If
    GetTemplatePath = swApp.GetUserPreferenceStringValue(swDefaultTemplateDrawing)
End Function

' ---------------------------------------------------------------------
' Part bounding box via IPartDoc::GetPartBox - meters, all bodies.
' Can be slightly loose (graphics box); fine for scale selection.
' ---------------------------------------------------------------------
Private Function GetPartExtents(swPart As SldWorks.PartDoc, _
                                ByRef pW As Double, ByRef pH As Double, _
                                ByRef pD As Double) As Boolean
    GetPartExtents = False
    Dim vBox As Variant
    vBox = swPart.GetPartBox(True)
    If IsEmpty(vBox) Then Exit Function
    pW = vBox(3) - vBox(0)   ' X extent
    pH = vBox(4) - vBox(1)   ' Y extent
    pD = vBox(5) - vBox(2)   ' Z extent
    If pW < 0.000001 And pH < 0.000001 And pD < 0.000001 Then Exit Function
    GetPartExtents = True
End Function

Private Function IsPlateLike(pW As Double, pH As Double, pD As Double) As Boolean
    Dim lo As Double, hi As Double
    lo = pW: If pH < lo Then lo = pH
    If pD < lo Then lo = pD
    hi = pW: If pH > hi Then hi = pH
    If pD > hi Then hi = pD
    If hi < 0.000001 Then
        IsPlateLike = False
    Else
        IsPlateLike = (lo / hi) <= PLATE_ASPECT_RATIO
    End If
End Function

' ---------------------------------------------------------------------
' Choose primary named view + layout slot sizes (model meters).
' Slot sizes drive scale and initial view centers; projected children
' of the primary still define true Top/Right orientations on the sheet.
' ---------------------------------------------------------------------
Private Sub ResolveOrientation(swModel As SldWorks.ModelDoc2, _
                               pW As Double, pH As Double, pD As Double, _
                               ByRef primaryName As String, _
                               ByRef orientLabel As String, _
                               ByRef fW As Double, ByRef fH As Double, _
                               ByRef tW As Double, ByRef tH As Double, _
                               ByRef rW As Double, ByRef rH As Double, _
                               ByRef usedTempView As Boolean)
    usedTempView = False

    Dim bestName As String, bestLabel As String
    BestFaceOrientation pW, pH, pD, bestName, bestLabel, fW, fH, tW, tH, rW, rH

    Select Case ORIENT_MODE
        Case 0
            primaryName = "*Front"
            orientLabel = "standard *Front"
            fW = pW: fH = pH
            tW = pW: tH = pD
            rW = pD: rH = pH
        Case 2
            On Error Resume Next
            swModel.DeleteNamedView ORIENT_TEMP_VIEW
            swModel.NameView ORIENT_TEMP_VIEW
            On Error GoTo 0
            ' NameView fails silently if the view already exists with that
            ' name on some versions; try using it regardless.
            primaryName = ORIENT_TEMP_VIEW
            usedTempView = True
            orientLabel = "current model view (layout ~ " & bestLabel & ")"
            ' Keep best-face footprint for scale; arbitrary 3D view size
            ' is not knowable from the bbox alone.
        Case Else ' 1 = best face
            primaryName = bestName
            orientLabel = "best face " & bestLabel
    End Select
End Sub

Private Sub BestFaceOrientation(pW As Double, pH As Double, pD As Double, _
                                ByRef primaryName As String, _
                                ByRef faceLabel As String, _
                                ByRef fW As Double, ByRef fH As Double, _
                                ByRef tW As Double, ByRef tH As Double, _
                                ByRef rW As Double, ByRef rH As Double)
    ' Projected areas for looking along each model axis.
    Dim areaXY As Double, areaXZ As Double, areaYZ As Double
    areaXY = pW * pH   ' look along Z -> *Front
    areaXZ = pW * pD   ' look along Y -> *Top
    areaYZ = pH * pD   ' look along X -> *Right

    If areaXY >= areaXZ And areaXY >= areaYZ Then
        primaryName = "*Front"
        faceLabel = "*Front (XY)"
        fW = pW: fH = pH
        tW = pW: tH = pD
        rW = pD: rH = pH
    ElseIf areaXZ >= areaYZ Then
        primaryName = "*Top"
        faceLabel = "*Top (XZ)"
        fW = pW: fH = pD
        tW = pW: tH = pH
        rW = pD: rH = pH
    Else
        primaryName = "*Right"
        faceLabel = "*Right (YZ)"
        fW = pD: fH = pH
        tW = pD: tH = pW
        rW = pW: rH = pH
    End If
End Sub

Private Sub CleanupTempView(swModel As SldWorks.ModelDoc2, usedTempView As Boolean)
    If Not usedTempView Then Exit Sub
    If swModel Is Nothing Then Exit Sub
    On Error Resume Next
    swModel.DeleteNamedView ORIENT_TEMP_VIEW
    On Error GoTo 0
End Sub

' Named-view fallbacks if CreateUnfoldedViewAt3 fails for children.
Private Sub ProjectionFallbacks(primaryName As String, _
                                ByRef fbTop As String, ByRef fbRight As String)
    Select Case primaryName
        Case "*Front"
            fbTop = "*Top": fbRight = "*Right"
        Case "*Back"
            fbTop = "*Top": fbRight = "*Left"
        Case "*Top"
            fbTop = "*Back": fbRight = "*Right"
        Case "*Bottom"
            fbTop = "*Front": fbRight = "*Right"
        Case "*Right"
            fbTop = "*Top": fbRight = "*Back"
        Case "*Left"
            fbTop = "*Top": fbRight = "*Front"
        Case Else
            ' Custom / temp orientation: prefer projection; named fallbacks
            ' are last-resort and may not match the primary orientation.
            fbTop = "*Top": fbRight = "*Right"
    End Select
End Sub

' ---------------------------------------------------------------------
' Sheet setup: read actual sheet size, compute + snap the scale from the
' oriented layout footprint, then apply scale WITHOUT rebuilding the
' sheet format. SetProperties2 is only used when FORCE_PAPER_B actually
' changes paper size - it is known to drop title blocks / .slddrt content
' when paper/template args are rewritten.
' Must run BEFORE views are placed so they adopt the sheet scale.
' ---------------------------------------------------------------------
Private Function SetupSheet(swApp As SldWorks.SldWorks, _
                            swDraw As SldWorks.DrawingDoc, _
                            fW As Double, fH As Double, _
                            tW As Double, tH As Double, _
                            rW As Double, rH As Double, _
                            pDiag As Double, _
                            ByRef sheetW As Double, ByRef sheetH As Double, _
                            ByRef scaleNum As Double, ByRef scaleDen As Double, _
                            ByRef sheetFmtUsed As String, _
                            ByRef diagInfo As String, _
                            ByRef setupErr As String) As Boolean
    SetupSheet = False
    setupErr = ""
    sheetFmtUsed = ""
    diagInfo = ""

    Dim swSheet As SldWorks.Sheet
    Set swSheet = swDraw.GetCurrentSheet

    Dim vProps As Variant
    vProps = swSheet.GetProperties
    Dim paperSize As Long, templateIn As Long
    Dim firstAngle As Boolean
    paperSize = CLng(vProps(0))
    templateIn = CLng(vProps(1))
    firstAngle = CBool(vProps(4))

    ' GetSize returns real extents even when GetProperties reports 0x0 for
    ' standard paper sizes. Fall back through props -> enum map.
    sheetW = 0#: sheetH = 0#
    On Error Resume Next
    swSheet.GetSize sheetW, sheetH
    On Error GoTo 0
    If sheetW <= 0 Or sheetH <= 0 Then
        sheetW = CDbl(vProps(5))
        sheetH = CDbl(vProps(6))
    End If

    ' Existing format path from the template (often empty for stock .drwdot).
    Dim fmtPath As String
    On Error Resume Next
    fmtPath = swSheet.GetTemplateName
    On Error GoTo 0
    Dim tplFmtName As String
    tplFmtName = fmtPath

    If FORCE_PAPER_B Then
        paperSize = swDwgPaperBsize
        sheetW = InchesToMeters(17#)
        sheetH = InchesToMeters(11#)
    ElseIf sheetW <= 0 Or sheetH <= 0 Then
        PaperSizeDims paperSize, sheetW, sheetH
        If sheetW <= 0 Then
            setupErr = "Could not determine the drawing sheet size from the template."
            Exit Function
        End If
    End If

    ' Resolve a .slddrt when the sheet has no format at all (stock
    ' Drawing.DRWDOT), or when it references one but renders no content
    ' (phantom reference - name kept, geometry/notes gone). A template
    ' whose .slddrt is missing on disk but whose EMBEDDED title block is
    ' real still shows notes, and is left alone.
    Dim needFmt As Boolean
    needFmt = (Len(fmtPath) = 0)
    If Not needFmt Then needFmt = SheetFormatLooksEmpty(swDraw)
    If Len(SHEET_FORMAT_OVERRIDE) > 0 Then
        fmtPath = SHEET_FORMAT_OVERRIDE
        needFmt = True
    ElseIf needFmt Then
        fmtPath = ResolveSheetFormatPath(swApp, paperSize, sheetW, sheetH)
    End If

    Dim availW As Double, availH As Double
    availW = sheetW - 2# * InchesToMeters(MARGIN_IN)
    availH = sheetH - InchesToMeters(MARGIN_IN) - InchesToMeters(MARGIN_BOTTOM_IN)
    If availW - InchesToMeters(GAP_IN) <= 0 Or availH - InchesToMeters(GAP_IN) <= 0 Then
        setupErr = "Sheet usable area is too small after margins " & _
                   "(" & Format$(sheetW / IN_TO_M, "0.00") & " x " & _
                   Format$(sheetH / IN_TO_M, "0.00") & " in). " & _
                   "Check MARGIN_* constants or the template sheet size."
        Exit Function
    End If

    ' 2x2 grid footprint in unscaled model meters.
    Dim col1m As Double, col2m As Double, row1m As Double, row2m As Double
    LayoutFootprint fW, fH, tW, tH, rW, rH, pDiag, col1m, col2m, row1m, row2m

    Dim rawScale As Double, sW As Double, sH As Double
    sW = (availW - InchesToMeters(GAP_IN)) / (col1m + col2m)
    sH = (availH - InchesToMeters(GAP_IN)) / (row1m + row2m)
    rawScale = IIf(sW < sH, sW, sH)
    If rawScale <= 0 Then
        setupErr = "The part is too large for the sheet even at the smallest " & _
                   "preferred scale. Adjust PREFERRED_SCALES or use a larger template."
        Exit Function
    End If

    SnapToPreferredScale rawScale, scaleNum, scaleDen

    Dim sheetName As String
    sheetName = swSheet.GetName

    Dim fmtLoadNote As String
    fmtLoadNote = "skipped (template already has a real format)"
    If needFmt And Len(fmtPath) > 0 And Len(Dir$(fmtPath)) > 0 Then
        ' Load the sheet format - the API equivalent of the File > New
        ' "Sheet Format/Size" dialog. Argument order per API help:
        ' Name, PaperSize, TemplateIn, Scale1, Scale2, FirstAngle,
        ' TemplateName, Width, Height, PropertyViewName.
        Dim fmtLoaded As Boolean
        On Error Resume Next
        fmtLoaded = swDraw.SetupSheet4(sheetName, paperSize, swDwgTemplateCustom, _
                                       scaleNum, scaleDen, firstAngle, fmtPath, _
                                       sheetW, sheetH, "")
        On Error GoTo 0
        fmtLoadNote = "SetupSheet4=" & CStr(fmtLoaded)
        If Not fmtLoaded Then
            ' Fallback: point the sheet at the .slddrt and reload it.
            ' ReloadTemplate is called late-bound so older type libraries
            ' without it still compile.
            Dim oSheet As Object
            On Error Resume Next
            swSheet.SetTemplateName fmtPath
            Set oSheet = swSheet
            oSheet.ReloadTemplate True
            On Error GoTo 0
            fmtLoadNote = fmtLoadNote & " + ReloadTemplate fallback"
        End If
        ' SetupSheet4/ReloadTemplate can rebuild the sheet behind this
        ' pointer - calls on the old object can succeed yet change
        ' nothing visible. Re-fetch before touching the sheet again.
        Set swSheet = swDraw.GetCurrentSheet
    ElseIf needFmt Then
        fmtLoadNote = "FAILED - no matching .slddrt found on this machine"
    End If

    ' Report the format the sheet ACTUALLY references, not what was asked.
    Dim fmtCheck As String
    On Error Resume Next
    fmtCheck = swSheet.GetTemplateName
    On Error GoTo 0
    If Len(fmtCheck) > 0 Then
        sheetFmtUsed = fmtCheck
        If SheetFormatLooksEmpty(swDraw) Then
            sheetFmtUsed = sheetFmtUsed & " (WARNING: no visible content)"
        End If
    End If

    ' Apply the computed scale and VERIFY it stuck (a template default
    ' left in place makes views render oversized). Retry on a freshly
    ' fetched sheet object; last resort is SetProperties2, which is known
    ' to stick but can drop sheet formats - only safe when the sheet has
    ' no format anyway.
    Dim scaleSet As Boolean
    On Error Resume Next
    scaleSet = swSheet.SetScale(scaleNum, scaleDen, True, True)
    On Error GoTo 0
    If Not SheetScaleMatches(swSheet, scaleNum, scaleDen) Then
        Set swSheet = swDraw.GetCurrentSheet
        On Error Resume Next
        scaleSet = swSheet.SetScale(scaleNum, scaleDen, True, True)
        On Error GoTo 0
    End If
    If Not SheetScaleMatches(swSheet, scaleNum, scaleDen) And Len(fmtCheck) = 0 Then
        On Error Resume Next
        swSheet.SetProperties2 paperSize, templateIn, scaleNum, scaleDen, _
                               firstAngle, sheetW, sheetH, False
        On Error GoTo 0
    End If

    Dim actN As Double, actD As Double
    actN = 0#: actD = 1#
    Set swSheet = swDraw.GetCurrentSheet
    GetSheetScale swSheet, actN, actD

    diagInfo = "Sheet " & Format$(sheetW / IN_TO_M, "0.00") & " x " & _
               Format$(sheetH / IN_TO_M, "0.00") & " in, paper enum " & _
               CStr(paperSize) & vbCrLf & _
               "Template format ref: " & _
               IIf(Len(tplFmtName) > 0, tplFmtName, "(none)") & vbCrLf & _
               "Needed a format: " & CStr(needFmt) & _
               IIf(needFmt, " - resolved: " & _
                   IIf(Len(fmtPath) > 0, fmtPath, "(nothing found)"), "") & vbCrLf & _
               "Format load: " & fmtLoadNote & vbCrLf & _
               "Scale: computed " & CStr(scaleNum) & ":" & CStr(scaleDen) & _
               " (raw " & Format$(rawScale, "0.00") & "), SetScale=" & _
               CStr(scaleSet) & ", sheet now " & CStr(actN) & ":" & CStr(actD) & _
               IIf(SheetScaleMatches(swSheet, scaleNum, scaleDen), "", "  <-- MISMATCH")

    On Error Resume Next
    swSheet.SheetFormatVisible = True
    On Error GoTo 0

    SetupSheet = True
End Function

' Sheet scale as reported by the sheet itself (GetProperties 2/3).
Private Function GetSheetScale(swSheet As SldWorks.Sheet, _
                               ByRef numOut As Double, _
                               ByRef denOut As Double) As Boolean
    GetSheetScale = False
    On Error Resume Next
    Dim vP As Variant
    vP = swSheet.GetProperties
    If IsEmpty(vP) Then
        On Error GoTo 0
        Exit Function
    End If
    numOut = CDbl(vP(2))
    denOut = CDbl(vP(3))
    GetSheetScale = (denOut > 0#)
    On Error GoTo 0
End Function

Private Function SheetScaleMatches(swSheet As SldWorks.Sheet, _
                                   num As Double, den As Double) As Boolean
    SheetScaleMatches = False
    Dim n As Double, dv As Double
    If Not GetSheetScale(swSheet, n, dv) Then Exit Function
    If n <= 0# Or num <= 0# Or den <= 0# Then Exit Function
    SheetScaleMatches = Abs(n / dv - num / den) < 0.000001
End Function

' True when the sheet shows no format content. Border/title-block text
' lives on the drawing's first (sheet) view, and every real title block
' carries notes - zero notes means nothing is actually drawn, even if
' GetTemplateName still returns a name.
Private Function SheetFormatLooksEmpty(swDraw As SldWorks.DrawingDoc) As Boolean
    SheetFormatLooksEmpty = True
    On Error Resume Next
    Dim swSheetView As SldWorks.View
    Set swSheetView = swDraw.GetFirstView
    If swSheetView Is Nothing Then
        On Error GoTo 0
        Exit Function
    End If
    Dim vNotes As Variant
    vNotes = swSheetView.GetNotes
    If IsArray(vNotes) Then
        SheetFormatLooksEmpty = (UBound(vNotes) < LBound(vNotes))
    ElseIf Not IsEmpty(vNotes) Then
        SheetFormatLooksEmpty = False
    End If
    On Error GoTo 0
End Function

' ---------------------------------------------------------------------
' Find a .slddrt matching the sheet paper size.
' Order: document "new sheet format" pref (if set), File Locations >
' Sheet Formats folders, then standard install paths.
' ---------------------------------------------------------------------
Private Function ResolveSheetFormatPath(swApp As SldWorks.SldWorks, _
                                        paperSize As Long, _
                                        sheetW As Double, sheetH As Double) As String
    ResolveSheetFormatPath = ""

    Dim candidate As String

    ' 0) Explicit default sheet format for new sheets (document property
    ' seed / last-used format). Often already a full .slddrt path.
    On Error Resume Next
    candidate = swApp.GetUserPreferenceStringValue(swFileLocationsNewSheetFormat)
    On Error GoTo 0
    If Len(candidate) > 0 Then
        If LCase$(Right$(candidate, 7)) = ".slddrt" And Len(Dir$(candidate)) > 0 Then
            ResolveSheetFormatPath = candidate
            Exit Function
        End If
    End If

    Dim fileName As String, prefix As String
    fileName = SheetFormatFileName(paperSize, sheetW, sheetH)
    If Len(fileName) = 0 Then Exit Function
    prefix = Split(fileName, " ")(0)   ' size letter: "b", "a4", ...

    Dim folders() As String
    folders = Split(SheetFormatFolderList(swApp), ";")

    ' Pass 1: the standard install file name in every known folder.
    ' Pass 2: any .slddrt starting with the same size prefix (covers
    ' renamed company formats like "B-Landscape TitleBlock.slddrt").
    ' Never falls back to a different paper size - a wrong-size format
    ' puts the title block off the sheet.
    ' Resume Next: a malformed File Locations entry makes Dir$ raise
    ' instead of returning "" - skip it, don't abort the macro. Every
    ' hit/found is pre-cleared so a swallowed error reads as "no match"
    ' rather than looping on a stale value.
    Dim pass As Long, f As Long
    Dim folder As String, hit As String, found As String
    On Error Resume Next
    For pass = 1 To 2
        For f = LBound(folders) To UBound(folders)
            folder = Trim$(folders(f))
            If Len(folder) > 0 Then
                If pass = 1 Then
                    candidate = JoinPath(folder, fileName)
                    found = ""
                    found = Dir$(candidate)
                    If Len(found) > 0 Then
                        ResolveSheetFormatPath = candidate
                        Exit Function
                    End If
                Else
                    hit = ""
                    hit = Dir$(JoinPath(folder, prefix & "*.slddrt"))
                    Do While Len(hit) > 0
                        ' Reject longer size names sharing the prefix
                        ' ("a*" must not match "a0 - landscape").
                        If Not IsNumeric(Mid$(LCase$(hit), Len(prefix) + 1, 1)) Then
                            ResolveSheetFormatPath = JoinPath(folder, hit)
                            Exit Function
                        End If
                        hit = ""
                        hit = Dir$()
                    Loop
                End If
            End If
        Next f
    Next pass
    On Error GoTo 0
End Function

' Candidate sheet-format folders, ";"-joined: File Locations > Sheet
' Formats first, then every installed SOLIDWORKS version's sheetformat
' folder (newest version first, english before other languages).
Private Function SheetFormatFolderList(swApp As SldWorks.SldWorks) As String
    Dim list As String

    Dim locStr As String
    On Error Resume Next
    locStr = swApp.GetUserPreferenceStringValue(swFileLocationsSheetFormat)
    On Error GoTo 0
    If Len(locStr) > 0 Then
        ' SW joins multiple folders with ; and sometimes newline.
        locStr = Replace(locStr, vbCrLf, ";")
        locStr = Replace(locStr, vbLf, ";")
        list = locStr
    End If

    Dim baseDir As String
    baseDir = Environ$("ProgramData")
    If Len(baseDir) = 0 Then baseDir = "C:\ProgramData"
    baseDir = baseDir & "\SolidWorks\"

    ' Collect "SOLIDWORKS *" dirs first - Dir$ enumerations cannot nest.
    Dim vers(0 To 20) As String, nVers As Long
    Dim d As String
    On Error Resume Next
    d = Dir$(baseDir & "SOLIDWORKS*", vbDirectory)
    Do While Len(d) > 0 And nVers <= UBound(vers)
        vers(nVers) = d
        nVers = nVers + 1
        d = ""
        d = Dir$()
    Loop
    On Error GoTo 0

    ' Newest first ("SOLIDWORKS 2026" > "SOLIDWORKS 2025" alphabetically).
    Dim i As Long, j As Long, tmp As String
    For i = 0 To nVers - 2
        For j = i + 1 To nVers - 1
            If vers(j) > vers(i) Then
                tmp = vers(i): vers(i) = vers(j): vers(j) = tmp
            End If
        Next j
    Next i

    Dim langDir As String, lang As String
    For i = 0 To nVers - 1
        langDir = baseDir & vers(i) & "\lang\"
        list = list & ";" & langDir & "english\sheetformat"
        On Error Resume Next
        lang = ""
        lang = Dir$(langDir & "*", vbDirectory)
        Do While Len(lang) > 0
            If lang <> "." And lang <> ".." And LCase$(lang) <> "english" Then
                list = list & ";" & langDir & lang & "\sheetformat"
            End If
            lang = ""
            lang = Dir$()
        Loop
        On Error GoTo 0
    Next i

    SheetFormatFolderList = list
End Function

' Standard English sheet-format file names used by SolidWorks install.
Private Function SheetFormatFileName(paperSize As Long, _
                                     sheetW As Double, sheetH As Double) As String
    Dim landscape As Boolean
    landscape = (sheetW >= sheetH) Or (sheetW <= 0 And sheetH <= 0)

    Select Case paperSize
        Case swDwgPaperAsize
            SheetFormatFileName = IIf(landscape, "a - landscape.slddrt", "a - portrait.slddrt")
        Case swDwgPaperAsizeVertical
            SheetFormatFileName = "a - portrait.slddrt"
        Case swDwgPaperBsize
            SheetFormatFileName = IIf(landscape, "b - landscape.slddrt", "b - portrait.slddrt")
        Case swDwgPaperCsize
            SheetFormatFileName = IIf(landscape, "c - landscape.slddrt", "c - portrait.slddrt")
        Case swDwgPaperDsize
            SheetFormatFileName = IIf(landscape, "d - landscape.slddrt", "d - portrait.slddrt")
        Case swDwgPaperEsize
            SheetFormatFileName = IIf(landscape, "e - landscape.slddrt", "e - portrait.slddrt")
        Case swDwgPaperA4size
            SheetFormatFileName = IIf(landscape, "a4 - landscape.slddrt", "a4 - portrait.slddrt")
        Case swDwgPaperA4sizeVertical
            SheetFormatFileName = "a4 - portrait.slddrt"
        Case swDwgPaperA3size
            SheetFormatFileName = IIf(landscape, "a3 - landscape.slddrt", "a3 - portrait.slddrt")
        Case swDwgPaperA2size
            SheetFormatFileName = IIf(landscape, "a2 - landscape.slddrt", "a2 - portrait.slddrt")
        Case swDwgPaperA1size
            SheetFormatFileName = IIf(landscape, "a1 - landscape.slddrt", "a1 - portrait.slddrt")
        Case swDwgPaperA0size
            SheetFormatFileName = IIf(landscape, "a0 - landscape.slddrt", "a0 - portrait.slddrt")
        Case Else
            ' User-defined / unknown: guess ANSI B landscape (most common US).
            SheetFormatFileName = "b - landscape.slddrt"
    End Select
End Function

Private Function JoinPath(folder As String, fileName As String) As String
    If Len(folder) = 0 Then
        JoinPath = fileName
    ElseIf Right$(folder, 1) = "\" Or Right$(folder, 1) = "/" Then
        JoinPath = folder & fileName
    Else
        JoinPath = folder & "\" & fileName
    End If
End Function

' ---------------------------------------------------------------------
' Set drawing length units to inches without calling swUnitSystem,
' which resets detailing / dimension-document properties to stock IPS
' defaults and wipes the template's dimension style.
' ---------------------------------------------------------------------
Private Sub ApplyInchUnits(swDrawModel As SldWorks.ModelDoc2)
    On Error Resume Next
    ' swUnitsLinear only - do NOT set swUnitSystem here.
    swDrawModel.SetUserPreferenceIntegerValue swUnitsLinear, swINCHES
    swDrawModel.SetUserPreferenceIntegerValue swUnitsDualLinear, swINCHES
    On Error GoTo 0
End Sub

Private Sub LayoutFootprint(fW As Double, fH As Double, _
                            tW As Double, tH As Double, _
                            rW As Double, rH As Double, _
                            pDiag As Double, _
                            ByRef col1m As Double, ByRef col2m As Double, _
                            ByRef row1m As Double, ByRef row2m As Double)
    col1m = fW: If tW > col1m Then col1m = tW
    col2m = rW: If pDiag > col2m Then col2m = pDiag
    row1m = fH: If rH > row1m Then row1m = rH
    row2m = tH: If pDiag > row2m Then row2m = pDiag
    ' Degenerate guards.
    If col1m < 0.000001 Then col1m = 0.000001
    If col2m < 0.000001 Then col2m = 0.000001
    If row1m < 0.000001 Then row1m = 0.000001
    If row2m < 0.000001 Then row2m = 0.000001
End Sub

Private Sub PaperSizeDims(paperSize As Long, ByRef w As Double, ByRef h As Double)
    Select Case paperSize
        Case swDwgPaperAsize:          w = InchesToMeters(11#):  h = InchesToMeters(8.5)
        Case swDwgPaperAsizeVertical:  w = InchesToMeters(8.5):  h = InchesToMeters(11#)
        Case swDwgPaperBsize:          w = InchesToMeters(17#):  h = InchesToMeters(11#)
        Case swDwgPaperCsize:          w = InchesToMeters(22#):  h = InchesToMeters(17#)
        Case swDwgPaperDsize:          w = InchesToMeters(34#):  h = InchesToMeters(22#)
        Case swDwgPaperEsize:          w = InchesToMeters(44#):  h = InchesToMeters(34#)
        Case swDwgPaperA4size:         w = 0.297: h = 0.21
        Case swDwgPaperA4sizeVertical: w = 0.21:  h = 0.297
        Case swDwgPaperA3size:         w = 0.42:  h = 0.297
        Case swDwgPaperA2size:         w = 0.594: h = 0.42
        Case swDwgPaperA1size:         w = 0.841: h = 0.594
        Case swDwgPaperA0size:         w = 1.189: h = 0.841
        Case Else:                     w = 0#:    h = 0#
    End Select
End Sub

Private Sub SnapToPreferredScale(rawScale As Double, _
                                 ByRef scaleNum As Double, ByRef scaleDen As Double)
    Dim entries() As String
    entries = Split(PREFERRED_SCALES, ",")
    Dim i As Long, parts() As String
    Dim n As Double, d As Double
    For i = LBound(entries) To UBound(entries)
        parts = Split(Trim$(entries(i)), ":")
        n = CDbl(parts(0)): d = CDbl(parts(1))
        scaleNum = n: scaleDen = d
        If n / d <= rawScale Then Exit Sub
    Next i
End Sub

' ---------------------------------------------------------------------
' View centers (sheet meters) for the 2 x 2 grid, group-centered.
' ---------------------------------------------------------------------
Private Sub ComputeViewCenters(fW As Double, fH As Double, _
                               tW As Double, tH As Double, _
                               rW As Double, rH As Double, _
                               pDiag As Double, _
                               sc As Double, sheetW As Double, sheetH As Double, _
                               ByRef pts() As Double)
    Dim gapM As Double
    gapM = InchesToMeters(GAP_IN)

    Dim col1m As Double, col2m As Double, row1m As Double, row2m As Double
    LayoutFootprint fW, fH, tW, tH, rW, rH, pDiag, col1m, col2m, row1m, row2m

    Dim col1 As Double, col2 As Double, row1 As Double, row2 As Double
    col1 = col1m * sc
    col2 = col2m * sc
    row1 = row1m * sc
    row2 = row2m * sc

    Dim availW As Double, availH As Double
    availW = sheetW - 2# * InchesToMeters(MARGIN_IN)
    availH = sheetH - InchesToMeters(MARGIN_IN) - InchesToMeters(MARGIN_BOTTOM_IN)

    Dim startX As Double, startY As Double
    startX = InchesToMeters(MARGIN_IN) + (availW - (col1 + gapM + col2)) / 2#
    startY = InchesToMeters(MARGIN_BOTTOM_IN) + (availH - (row1 + gapM + row2)) / 2#

    pts(VI_FRONT, 0) = startX + col1 / 2#
    pts(VI_FRONT, 1) = startY + row1 / 2#
    pts(VI_RIGHT, 0) = startX + col1 + gapM + col2 / 2#
    pts(VI_RIGHT, 1) = pts(VI_FRONT, 1)
    pts(VI_TOP, 0) = pts(VI_FRONT, 0)
    pts(VI_TOP, 1) = startY + row1 + gapM + row2 / 2#
    pts(VI_ISO, 0) = pts(VI_RIGHT, 0)
    pts(VI_ISO, 1) = pts(VI_TOP, 1)
End Sub

' ---------------------------------------------------------------------
' Primary named (or temp) model view + projected Top/Right + Iso.
' ---------------------------------------------------------------------
Private Function PlaceViews(swDraw As SldWorks.DrawingDoc, _
                            swDrawModel As SldWorks.ModelDoc2, _
                            partPath As String, primaryName As String, _
                            pts() As Double, _
                            ByRef vViews() As SldWorks.View, _
                            ByRef failedView As String) As Boolean
    PlaceViews = False

    Dim fbTop As String, fbRight As String
    ProjectionFallbacks primaryName, fbTop, fbRight

    Set vViews(VI_FRONT) = swDraw.CreateDrawViewFromModelView3( _
        partPath, primaryName, pts(VI_FRONT, 0), pts(VI_FRONT, 1), 0#)
    If vViews(VI_FRONT) Is Nothing Then failedView = "primary (" & primaryName & ")": Exit Function

    Set vViews(VI_TOP) = ProjectOrNamed(swDraw, swDrawModel, vViews(VI_FRONT), _
        partPath, fbTop, pts(VI_TOP, 0), pts(VI_TOP, 1))
    If vViews(VI_TOP) Is Nothing Then failedView = "Top": Exit Function

    Set vViews(VI_RIGHT) = ProjectOrNamed(swDraw, swDrawModel, vViews(VI_FRONT), _
        partPath, fbRight, pts(VI_RIGHT, 0), pts(VI_RIGHT, 1))
    If vViews(VI_RIGHT) Is Nothing Then failedView = "Right": Exit Function

    Set vViews(VI_ISO) = swDraw.CreateDrawViewFromModelView3( _
        partPath, "*Isometric", pts(VI_ISO, 0), pts(VI_ISO, 1), 0#)
    If vViews(VI_ISO) Is Nothing Then failedView = "Isometric": Exit Function

    swDrawModel.ClearSelection2 True
    PlaceViews = True
End Function

Private Function ProjectOrNamed(swDraw As SldWorks.DrawingDoc, _
                                swDrawModel As SldWorks.ModelDoc2, _
                                parentView As SldWorks.View, _
                                partPath As String, namedView As String, _
                                x As Double, y As Double) As SldWorks.View
    Dim v As SldWorks.View

    If SelectViewAt(swDrawModel, parentView) Then
        Set v = swDraw.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If

    If v Is Nothing Then
        Set v = swDraw.CreateDrawViewFromModelView3(partPath, namedView, x, y, 0#)
    End If
    Set ProjectOrNamed = v
End Function

Private Function SelectViewAt(swDrawModel As SldWorks.ModelDoc2, _
                              swView As SldWorks.View) As Boolean
    Dim vPos As Variant
    vPos = swView.Position
    swDrawModel.ClearSelection2 True
    SelectViewAt = swDrawModel.Extension.SelectByID2( _
        swView.Name, "DRAWINGVIEW", CDbl(vPos(0)), CDbl(vPos(1)), 0#, _
        False, 0, Nothing, 0)
End Function

Private Sub SetIsoDisplay(swIsoView As SldWorks.View, sc As Double)
    On Error Resume Next
    If ISO_SHADED Then
        swIsoView.SetDisplayMode3 False, swSHADED_EDGES, False, True
    Else
        swIsoView.SetDisplayMode3 False, swHIDDEN, False, True
    End If
    If ISO_SCALE_FACTOR <> 1# Then
        swIsoView.UseSheetScale = False
        swIsoView.ScaleDecimal = sc * ISO_SCALE_FACTOR
    End If
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------
' Shift all views by one common delta so the group outline is centered
' in the usable area. Safe for projected children (uniform delta).
' ---------------------------------------------------------------------
Private Sub CenterViewsPass(swDrawModel As SldWorks.ModelDoc2, _
                            vViews() As SldWorks.View, _
                            sheetW As Double, sheetH As Double)
    On Error Resume Next

    Dim minX As Double, minY As Double, maxX As Double, maxY As Double
    If Not GroupOutline(vViews, minX, minY, maxX, maxY) Then Exit Sub

    Dim targetCx As Double, targetCy As Double
    targetCx = InchesToMeters(MARGIN_IN) + _
               (sheetW - 2# * InchesToMeters(MARGIN_IN)) / 2#
    targetCy = InchesToMeters(MARGIN_BOTTOM_IN) + _
               (sheetH - InchesToMeters(MARGIN_IN) - InchesToMeters(MARGIN_BOTTOM_IN)) / 2#

    Dim dx As Double, dy As Double
    dx = targetCx - (minX + maxX) / 2#
    dy = targetCy - (minY + maxY) / 2#
    If Abs(dx) < 0.0005 And Abs(dy) < 0.0005 Then Exit Sub

    Dim i As Long, vPos As Variant
    For i = VI_FRONT To VI_ISO
        vPos = vViews(i).Position
        vPos(0) = vPos(0) + dx
        vPos(1) = vPos(1) + dy
        vViews(i).Position = vPos
    Next i

    On Error GoTo 0
End Sub

Private Function GroupOutline(vViews() As SldWorks.View, _
                              ByRef minX As Double, ByRef minY As Double, _
                              ByRef maxX As Double, ByRef maxY As Double) As Boolean
    GroupOutline = False
    minX = 1E+30: minY = 1E+30: maxX = -1E+30: maxY = -1E+30

    Dim i As Long, vOutline As Variant
    For i = VI_FRONT To VI_ISO
        vOutline = vViews(i).GetOutline
        If Not IsEmpty(vOutline) Then
            If vOutline(0) < minX Then minX = vOutline(0)
            If vOutline(1) < minY Then minY = vOutline(1)
            If vOutline(2) > maxX Then maxX = vOutline(2)
            If vOutline(3) > maxY Then maxY = vOutline(3)
            GroupOutline = True
        End If
    Next i
End Function

' ---------------------------------------------------------------------
' Space views out on the 2x2 grid from their ACTUAL outlines (which
' include attached dimensions), so estimate errors or dimension growth
' can never leave views overlapping. Projected Top/Right children are
' alignment-locked to the primary, so each is moved only along its free
' axis; the iso is unaligned and gets both. Neighboring outlines end up
' exactly GAP_IN apart, which also tightens over-generous placements.
' ---------------------------------------------------------------------
Private Sub SpaceOutViews(vViews() As SldWorks.View)
    On Error Resume Next

    Dim gapM As Double
    gapM = InchesToMeters(GAP_IN)

    ' "outR" not "oR" - VBA is case-insensitive, so oR collides with the
    ' reserved keyword Or and fails to compile.
    Dim outF As Variant, outT As Variant, outR As Variant, outI As Variant
    outF = vViews(VI_FRONT).GetOutline
    If IsEmpty(outF) Then Exit Sub

    Dim d As Double

    ' Top: outline bottom sits gapM above the primary's outline top.
    ' The cached outline is shifted by the same delta instead of re-read,
    ' so stale outlines before a rebuild can't skew the iso step below.
    outT = vViews(VI_TOP).GetOutline
    If Not IsEmpty(outT) Then
        d = (CDbl(outF(3)) + gapM) - CDbl(outT(1))
        MoveViewBy vViews(VI_TOP), 0#, d
        outT(1) = CDbl(outT(1)) + d
        outT(3) = CDbl(outT(3)) + d
    End If

    ' Right: outline left sits gapM right of the primary's outline right.
    outR = vViews(VI_RIGHT).GetOutline
    If Not IsEmpty(outR) Then
        d = (CDbl(outF(2)) + gapM) - CDbl(outR(0))
        MoveViewBy vViews(VI_RIGHT), d, 0#
        outR(0) = CDbl(outR(0)) + d
        outR(2) = CDbl(outR(2)) + d
    End If

    ' Iso: into the top-right cell - right of the Front/Top column
    ' (aligned with Right's left edge) and above the Front/Right row
    ' (aligned with Top's bottom edge). The scale search already reserved
    ' this corner cell via pDiag in LayoutFootprint.
    outI = vViews(VI_ISO).GetOutline
    If IsEmpty(outI) Then
        On Error GoTo 0
        Exit Sub
    End If

    Dim isoLeft As Double, isoBottom As Double
    isoLeft = CDbl(outF(2)) + gapM
    If Not IsEmpty(outR) Then
        If CDbl(outR(0)) > isoLeft Then isoLeft = CDbl(outR(0))
    End If
    If Not IsEmpty(outT) Then
        If CDbl(outT(2)) + gapM > isoLeft Then isoLeft = CDbl(outT(2)) + gapM
    End If

    isoBottom = CDbl(outF(3)) + gapM
    If Not IsEmpty(outT) Then
        If CDbl(outT(1)) > isoBottom Then isoBottom = CDbl(outT(1))
    End If
    If Not IsEmpty(outR) Then
        If CDbl(outR(3)) + gapM > isoBottom Then isoBottom = CDbl(outR(3)) + gapM
    End If

    MoveViewBy vViews(VI_ISO), isoLeft - CDbl(outI(0)), isoBottom - CDbl(outI(1))
    On Error GoTo 0
End Sub

' Setting Position on an aligned projected view only moves it along its
' free axis - SolidWorks clamps the locked one, so this is always safe.
Private Sub MoveViewBy(swView As SldWorks.View, dx As Double, dy As Double)
    If Abs(dx) < 0.00001 And Abs(dy) < 0.00001 Then Exit Sub
    Dim vPos As Variant
    vPos = swView.Position
    vPos(0) = CDbl(vPos(0)) + dx
    vPos(1) = CDbl(vPos(1)) + dy
    swView.Position = vPos
End Sub

Private Function ViewsFitInMargins(vViews() As SldWorks.View, _
                                   sheetW As Double, sheetH As Double) As Boolean
    ViewsFitInMargins = False
    Dim minX As Double, minY As Double, maxX As Double, maxY As Double
    If Not GroupOutline(vViews, minX, minY, maxX, maxY) Then Exit Function

    Dim tol As Double
    tol = InchesToMeters(0.05)

    Dim leftM As Double, rightM As Double, botM As Double, topM As Double
    leftM = InchesToMeters(MARGIN_IN)
    rightM = sheetW - InchesToMeters(MARGIN_IN)
    botM = InchesToMeters(MARGIN_BOTTOM_IN)
    topM = sheetH - InchesToMeters(MARGIN_IN)

    ViewsFitInMargins = (minX >= leftM - tol) And (maxX <= rightM + tol) And _
                        (minY >= botM - tol) And (maxY <= topM + tol)
End Function

' ---------------------------------------------------------------------
' After dimensions (which grow GetOutline), re-center and step down the
' preferred scale until the group fits in the margins or scale is min.
' ---------------------------------------------------------------------
Private Sub FitAfterDimensions(swDraw As SldWorks.DrawingDoc, _
                               swDrawModel As SldWorks.ModelDoc2, _
                               vViews() As SldWorks.View, _
                               sheetW As Double, sheetH As Double, _
                               ByRef scaleNum As Double, ByRef scaleDen As Double)
    On Error Resume Next

    Dim guard As Long
    Dim swSheet As SldWorks.Sheet
    Set swSheet = swDraw.GetCurrentSheet

    ' Second chance for the sheet scale, now that views exist: re-assert
    ' if the early SetupSheet call did not stick. SetProperties2 is the
    ' last resort and only touched when the sheet carries no format.
    If Not SheetScaleMatches(swSheet, scaleNum, scaleDen) Then
        swSheet.SetScale scaleNum, scaleDen, True, True
        If Not SheetScaleMatches(swSheet, scaleNum, scaleDen) Then
            Dim fmtName As String
            fmtName = ""
            fmtName = swSheet.GetTemplateName
            If Len(fmtName) = 0 Then
                Dim vP As Variant
                vP = swSheet.GetProperties
                If IsArray(vP) Then
                    swSheet.SetProperties2 CLng(vP(0)), CLng(vP(1)), _
                        scaleNum, scaleDen, CBool(vP(4)), sheetW, sheetH, False
                End If
            End If
        End If
    End If

    For guard = 1 To 12
        swDrawModel.EditRebuild3
        If SPACE_OUT_VIEWS Then SpaceOutViews vViews
        CenterViewsPass swDrawModel, vViews, sheetW, sheetH
        swDrawModel.EditRebuild3

        If ViewsFitInMargins(vViews, sheetW, sheetH) Then Exit For
        If Not StepDownScale(scaleNum, scaleDen) Then Exit For

        swSheet.SetScale scaleNum, scaleDen, True, True
        SetIsoDisplay vViews(VI_ISO), scaleNum / scaleDen
    Next guard

    ' Grow pass: climb toward the large end of PREFERRED_SCALES while the
    ' real outlines still fit; on the first overflow, back off one step.
    If GROW_SCALE_TO_FIT Then
        For guard = 1 To 12
            If Not ViewsFitInMargins(vViews, sheetW, sheetH) Then Exit For
            If Not StepUpScale(scaleNum, scaleDen) Then Exit For

            swSheet.SetScale scaleNum, scaleDen, True, True
            SetIsoDisplay vViews(VI_ISO), scaleNum / scaleDen
            swDrawModel.EditRebuild3
            If SPACE_OUT_VIEWS Then SpaceOutViews vViews
            CenterViewsPass swDrawModel, vViews, sheetW, sheetH
            swDrawModel.EditRebuild3

            If Not ViewsFitInMargins(vViews, sheetW, sheetH) Then
                ' One step too far - back off and let the tail re-settle.
                StepDownScale scaleNum, scaleDen
                swSheet.SetScale scaleNum, scaleDen, True, True
                SetIsoDisplay vViews(VI_ISO), scaleNum / scaleDen
                swDrawModel.EditRebuild3
                Exit For
            End If
        Next guard
    End If

    swDrawModel.EditRebuild3
    If SPACE_OUT_VIEWS Then SpaceOutViews vViews
    CenterViewsPass swDrawModel, vViews, sheetW, sheetH
    On Error GoTo 0
End Sub

' Move one step toward the LARGE end of PREFERRED_SCALES. False if already
' on the largest entry or current scale is not in the table.
Private Function StepUpScale(ByRef scaleNum As Double, _
                             ByRef scaleDen As Double) As Boolean
    StepUpScale = False
    Dim entries() As String
    entries = Split(PREFERRED_SCALES, ",")

    Dim i As Long, parts() As String
    Dim n As Double, d As Double
    For i = LBound(entries) To UBound(entries)
        parts = Split(Trim$(entries(i)), ":")
        n = CDbl(parts(0)): d = CDbl(parts(1))
        If Abs(n - scaleNum) < 0.0000001 And Abs(d - scaleDen) < 0.0000001 Then
            If i <= LBound(entries) Then Exit Function
            parts = Split(Trim$(entries(i - 1)), ":")
            scaleNum = CDbl(parts(0))
            scaleDen = CDbl(parts(1))
            StepUpScale = True
            Exit Function
        End If
    Next i
End Function

' Move one step toward the small end of PREFERRED_SCALES. False if already
' on the smallest entry or current scale is not in the table.
Private Function StepDownScale(ByRef scaleNum As Double, _
                               ByRef scaleDen As Double) As Boolean
    StepDownScale = False
    Dim entries() As String
    entries = Split(PREFERRED_SCALES, ",")

    Dim i As Long, parts() As String
    Dim n As Double, d As Double
    For i = LBound(entries) To UBound(entries)
        parts = Split(Trim$(entries(i)), ":")
        n = CDbl(parts(0)): d = CDbl(parts(1))
        If Abs(n - scaleNum) < 0.0000001 And Abs(d - scaleDen) < 0.0000001 Then
            If i >= UBound(entries) Then Exit Function
            parts = Split(Trim$(entries(i + 1)), ":")
            scaleNum = CDbl(parts(0))
            scaleDen = CDbl(parts(1))
            StepDownScale = True
            Exit Function
        End If
    Next i
End Function

' ---------------------------------------------------------------------
' Dimension the orthographic views (model import, then autodim fallback).
' dimSource describes what produced the final set (before filtering).
' ---------------------------------------------------------------------
Private Function InsertDims(swDraw As SldWorks.DrawingDoc, _
                            swDrawModel As SldWorks.ModelDoc2, _
                            vViews() As SldWorks.View, _
                            isPlate As Boolean, _
                            ByRef dimSource As String) As Long
    Dim typesMarked As Long, typesAll As Long
    typesMarked = swInsertDimensionsMarkedForDrawing Or _
                  swInsertHoleWizardProfileDimensions Or _
                  swInsertHoleWizardLocationDimensions
    typesAll = typesMarked Or swInsertDimensionsNotMarkedForDrawing

    Dim total As Long
    Dim vAnns As Variant
    dimSource = "none"

    total = InsertDimsPerView(swDraw, swDrawModel, vViews, typesMarked)
    If total > 0 Then dimSource = "model (marked)"

    ActivateCurrentSheet swDraw
    swDrawModel.ClearSelection2 True

    If total = 0 Then
        vAnns = InsertModelDims(swDraw, typesMarked, True, True)
        total = AnnCount(vAnns)
        If total > 0 Then dimSource = "model (marked, sheet)"
    End If

    If total = 0 Then
        vAnns = InsertModelDims(swDraw, typesAll, True, True)
        total = AnnCount(vAnns)
        If total > 0 Then dimSource = "model (all)"
    End If

    If total = 0 Then
        vAnns = InsertModelDims(swDraw, swInsertDimensions, True, True)
        total = AnnCount(vAnns)
        If total > 0 Then dimSource = "model (legacy)"
    End If

    ActivateCurrentSheet swDraw
    swDrawModel.ClearSelection2 True
    swDrawModel.EditRebuild3

    If total = 0 Then total = CountDimsOnViews(vViews)

    If total = 0 And AUTODIM_FALLBACK Then
        total = AutodimOrthoViews(swDraw, swDrawModel, vViews, isPlate)
        If total > 0 Then
            If isPlate And AUTODIM_ORDINATE_PLATES Then
                dimSource = "autodim ordinate"
            Else
                dimSource = "autodim baseline"
            End If
        End If
    End If

    InsertDims = total
End Function

Private Function AutodimOrthoViews(swDraw As SldWorks.DrawingDoc, _
                                   swDrawModel As SldWorks.ModelDoc2, _
                                   vViews() As SldWorks.View, _
                                   isPlate As Boolean) As Long
    Dim order As Variant
    order = Array(VI_FRONT, VI_TOP, VI_RIGHT)

    Dim hScheme As Long, vScheme As Long
    If isPlate And AUTODIM_ORDINATE_PLATES Then
        hScheme = swAutodimSchemeOrdinate
        vScheme = swAutodimSchemeOrdinate
    Else
        hScheme = swAutodimSchemeBaseline
        vScheme = swAutodimSchemeBaseline
    End If

    Dim before As Long, after As Long, i As Long, status As Long
    before = CountDimsOnViews(vViews)

    For i = LBound(order) To UBound(order)
        swDrawModel.ClearSelection2 True
        swDraw.ActivateView vViews(order(i)).Name
        If SelectViewAt(swDrawModel, vViews(order(i))) Then
            status = swDraw.AutoDimension( _
                swAutodimEntitiesAll, _
                hScheme, _
                swAutodimHorizontalPlacementAbove, _
                vScheme, _
                swAutodimVerticalPlacementRight)
        End If
    Next i

    ActivateCurrentSheet swDraw
    swDrawModel.ClearSelection2 True
    swDrawModel.EditRebuild3

    after = CountDimsOnViews(vViews)
    If after > before Then
        AutodimOrthoViews = after - before
    Else
        AutodimOrthoViews = 0
    End If
End Function

Private Function InsertDimsPerView(swDraw As SldWorks.DrawingDoc, _
                                   swDrawModel As SldWorks.ModelDoc2, _
                                   vViews() As SldWorks.View, _
                                   types As Long) As Long
    Dim order As Variant
    order = Array(VI_FRONT, VI_TOP, VI_RIGHT)

    Dim total As Long, i As Long
    Dim vAnns As Variant
    For i = LBound(order) To UBound(order)
        swDraw.ActivateView vViews(order(i)).Name
        If SelectViewAt(swDrawModel, vViews(order(i))) Then
            vAnns = InsertModelDims(swDraw, types, False, True)
            total = total + AnnCount(vAnns)
        End If
    Next i
    InsertDimsPerView = total
End Function

Private Function InsertModelDims(swDraw As SldWorks.DrawingDoc, _
                                 types As Long, _
                                 allViews As Boolean, _
                                 eliminateDupes As Boolean) As Variant
    InsertModelDims = swDraw.InsertModelAnnotations3( _
        swImportModelItemsFromEntireModel, _
        types, _
        allViews, _
        eliminateDupes, _
        False, _
        True)
End Function

Private Sub ActivateCurrentSheet(swDraw As SldWorks.DrawingDoc)
    Dim swSheet As SldWorks.Sheet
    Set swSheet = swDraw.GetCurrentSheet
    swDraw.ActivateSheet swSheet.GetName
End Sub

Private Function AnnCount(vAnns As Variant) As Long
    AnnCount = 0
    On Error Resume Next
    If IsEmpty(vAnns) Then Exit Function
    If IsArray(vAnns) Then
        AnnCount = UBound(vAnns) - LBound(vAnns) + 1
    ElseIf IsObject(vAnns) Then
        If Not vAnns Is Nothing Then AnnCount = 1
    End If
    On Error GoTo 0
End Function

Private Function CountDimsOnViews(vViews() As SldWorks.View) As Long
    Dim total As Long, i As Long, vDims As Variant
    For i = VI_FRONT To VI_RIGHT
        vDims = vViews(i).GetDisplayDimensions
        total = total + AnnCount(vDims)
    Next i
    CountDimsOnViews = total
End Function

' ---------------------------------------------------------------------
' Quality filters on inserted/autodim dimensions:
'   1. Drop linear/radial/diameter dims below MIN_DIM_IN
'   2. Drop same-value dims already shown on an earlier ortho view
'   3. Cap each view at MAX_DIMS_PER_VIEW (keep largest values)
' Returns how many display dimensions were deleted.
' ---------------------------------------------------------------------
Private Function FilterDims(swDraw As SldWorks.DrawingDoc, _
                            swDrawModel As SldWorks.ModelDoc2, _
                            vViews() As SldWorks.View) As Long
    On Error Resume Next
    Dim deleted As Long
    deleted = 0

    Dim minM As Double, tolM As Double
    minM = InchesToMeters(MIN_DIM_IN)
    tolM = InchesToMeters(DIM_VALUE_TOL_IN)

    ' --- 1. Tiny dims -------------------------------------------------
    deleted = deleted + DeleteTinyDims(swDrawModel, vViews, minM)

    ' --- 2. Cross-view value duplicates (Front keeps priority) --------
    deleted = deleted + DeleteCrossViewDupes(swDrawModel, vViews, tolM)

    ' --- 3. Per-view cap ----------------------------------------------
    If MAX_DIMS_PER_VIEW > 0 Then
        deleted = deleted + CapDimsPerView(swDrawModel, vViews, MAX_DIMS_PER_VIEW)
    End If

    ActivateCurrentSheet swDraw
    swDrawModel.ClearSelection2 True
    swDrawModel.EditRebuild3

    FilterDims = deleted
    On Error GoTo 0
End Function

Private Function DeleteTinyDims(swDrawModel As SldWorks.ModelDoc2, _
                                vViews() As SldWorks.View, _
                                minM As Double) As Long
    Dim deleted As Long, i As Long, j As Long
    Dim vDims As Variant
    Dim swDispDim As SldWorks.DisplayDimension
    Dim dimType As Long, dimVal As Double

    For i = VI_FRONT To VI_RIGHT
        vDims = vViews(i).GetDisplayDimensions
        If IsEmpty(vDims) Then GoTo NextTinyView
        If Not IsArray(vDims) Then
            Set swDispDim = vDims
            If GetLengthDimInfo(swDispDim, dimType, dimVal) Then
                If dimVal < minM Then
                    If DeleteOneDim(swDrawModel, swDispDim) Then deleted = deleted + 1
                End If
            End If
            GoTo NextTinyView
        End If
        ' Walk high->low so deletions don't scramble indices we still need.
        For j = UBound(vDims) To LBound(vDims) Step -1
            Set swDispDim = vDims(j)
            If GetLengthDimInfo(swDispDim, dimType, dimVal) Then
                If dimVal < minM Then
                    If DeleteOneDim(swDrawModel, swDispDim) Then deleted = deleted + 1
                End If
            End If
        Next j
NextTinyView:
    Next i
    DeleteTinyDims = deleted
End Function

Private Function DeleteCrossViewDupes(swDrawModel As SldWorks.ModelDoc2, _
                                      vViews() As SldWorks.View, _
                                      tolM As Double) As Long
    Dim deleted As Long
    Dim vi As Long, vj As Long, i As Long, j As Long
    Dim dimsA As Variant, dimsB As Variant
    Dim dA As SldWorks.DisplayDimension, dB As SldWorks.DisplayDimension
    Dim tA As Long, tB As Long, valA As Double, valB As Double
    Dim killB As Boolean

    ' For each later view, drop dims whose value already exists earlier.
    For vj = VI_TOP To VI_RIGHT
        dimsB = vViews(vj).GetDisplayDimensions
        If IsEmpty(dimsB) Then GoTo NextLaterView
        If Not IsArray(dimsB) Then
            ' Single dim on later view.
            Set dB = dimsB
            If GetLengthDimInfo(dB, tB, valB) Then
                If ValueExistsOnEarlierView(vViews, vj, valB, tolM) Then
                    If DeleteOneDim(swDrawModel, dB) Then deleted = deleted + 1
                End If
            End If
            GoTo NextLaterView
        End If

        For j = UBound(dimsB) To LBound(dimsB) Step -1
            Set dB = dimsB(j)
            If GetLengthDimInfo(dB, tB, valB) Then
                If ValueExistsOnEarlierView(vViews, vj, valB, tolM) Then
                    If DeleteOneDim(swDrawModel, dB) Then deleted = deleted + 1
                End If
            End If
        Next j
NextLaterView:
    Next vj

    DeleteCrossViewDupes = deleted
End Function

Private Function ValueExistsOnEarlierView(vViews() As SldWorks.View, _
                                          laterIdx As Long, _
                                          valM As Double, _
                                          tolM As Double) As Boolean
    ValueExistsOnEarlierView = False
    Dim vi As Long, i As Long
    Dim dimsA As Variant
    Dim dA As SldWorks.DisplayDimension
    Dim tA As Long, valA As Double

    For vi = VI_FRONT To laterIdx - 1
        dimsA = vViews(vi).GetDisplayDimensions
        If IsEmpty(dimsA) Then GoTo NextEarlier
        If Not IsArray(dimsA) Then
            Set dA = dimsA
            If GetLengthDimInfo(dA, tA, valA) Then
                If Abs(valA - valM) <= tolM Then
                    ValueExistsOnEarlierView = True
                    Exit Function
                End If
            End If
            GoTo NextEarlier
        End If
        For i = LBound(dimsA) To UBound(dimsA)
            Set dA = dimsA(i)
            If GetLengthDimInfo(dA, tA, valA) Then
                If Abs(valA - valM) <= tolM Then
                    ValueExistsOnEarlierView = True
                    Exit Function
                End If
            End If
        Next i
NextEarlier:
    Next vi
End Function

Private Function CapDimsPerView(swDrawModel As SldWorks.ModelDoc2, _
                                vViews() As SldWorks.View, _
                                maxPerView As Long) As Long
    Dim deleted As Long, i As Long, j As Long, k As Long
    Dim vDims As Variant
    Dim swDispDim As SldWorks.DisplayDimension
    Dim dimType As Long, dimVal As Double
    Dim n As Long
    Dim vals() As Double
    Dim idxs() As Long
    Dim tmpV As Double, tmpI As Long

    For i = VI_FRONT To VI_RIGHT
        vDims = vViews(i).GetDisplayDimensions
        If IsEmpty(vDims) Then GoTo NextCapView
        If Not IsArray(vDims) Then GoTo NextCapView

        n = 0
        For j = LBound(vDims) To UBound(vDims)
            Set swDispDim = vDims(j)
            If GetLengthDimInfo(swDispDim, dimType, dimVal) Then
                n = n + 1
                ReDim Preserve vals(1 To n)
                ReDim Preserve idxs(1 To n)
                vals(n) = dimVal
                idxs(n) = j
            End If
        Next j

        If n <= maxPerView Then GoTo NextCapView

        ' Sort ascending by value (bubble - n is small).
        For j = 1 To n - 1
            For k = j + 1 To n
                If vals(k) < vals(j) Then
                    tmpV = vals(j): vals(j) = vals(k): vals(k) = tmpV
                    tmpI = idxs(j): idxs(j) = idxs(k): idxs(k) = tmpI
                End If
            Next k
        Next j

        ' Delete the smallest extras (first n - maxPerView after sort).
        For j = 1 To (n - maxPerView)
            Set swDispDim = vDims(idxs(j))
            If DeleteOneDim(swDrawModel, swDispDim) Then deleted = deleted + 1
        Next j
NextCapView:
    Next i
    CapDimsPerView = deleted
End Function

' True if dim is a length-like type; valM = absolute system value (meters).
Private Function GetLengthDimInfo(swDispDim As SldWorks.DisplayDimension, _
                                  ByRef dimType As Long, _
                                  ByRef valM As Double) As Boolean
    GetLengthDimInfo = False
    On Error Resume Next
    If swDispDim Is Nothing Then Exit Function

    dimType = swDispDim.Type2
    Select Case dimType
        Case swLinearDimension, swHorLinearDimension, swVertLinearDimension, _
             swRadialDimension, swDiameterDimension, _
             swRadialLinearDimension, swDiametricLinearDimension, _
             swOrdinateDimension, swHorOrdinateDimension, swVertOrdinateDimension, _
             swArcLengthDimension, swChamferDimension, swZAxisDimension
            ' ok
        Case Else
            Exit Function   ' angular / unknown - leave alone
    End Select

    Dim swDim As SldWorks.Dimension
    Set swDim = swDispDim.GetDimension2(0)
    If swDim Is Nothing Then Set swDim = swDispDim.GetDimension
    If swDim Is Nothing Then Exit Function

    valM = Abs(swDim.SystemValue)
    GetLengthDimInfo = True
    On Error GoTo 0
End Function

Private Function DeleteOneDim(swDrawModel As SldWorks.ModelDoc2, _
                              swDispDim As SldWorks.DisplayDimension) As Boolean
    DeleteOneDim = False
    On Error Resume Next
    If swDispDim Is Nothing Then Exit Function

    Dim swSelMgr As SldWorks.SelectionMgr
    Dim swSelData As SldWorks.SelectData
    Set swSelMgr = swDrawModel.SelectionManager
    Set swSelData = swSelMgr.CreateSelectData

    swDrawModel.ClearSelection2 True
    If SelectDispDim(swDrawModel, swDispDim, swSelData) > 0 Then
        swDrawModel.EditDelete
        DeleteOneDim = True
    End If
    On Error GoTo 0
End Function

' ---------------------------------------------------------------------
' Tools > Align > Auto Arrange Dimensions, per orthographic view.
' ---------------------------------------------------------------------
Private Sub ArrangeDims(swDraw As SldWorks.DrawingDoc, _
                        swDrawModel As SldWorks.ModelDoc2, _
                        vViews() As SldWorks.View)
    On Error Resume Next

    Dim swSelMgr As SldWorks.SelectionMgr
    Dim swSelData As SldWorks.SelectData
    Set swSelMgr = swDrawModel.SelectionManager

    Dim i As Long, j As Long
    Dim vDims As Variant
    Dim swDispDim As SldWorks.DisplayDimension
    Dim selected As Long
    Dim spacingM As Double
    spacingM = InchesToMeters(ARRANGE_SPACING_IN)

    For i = VI_FRONT To VI_RIGHT
        swDrawModel.ClearSelection2 True
        selected = 0
        vDims = vViews(i).GetDisplayDimensions
        If IsEmpty(vDims) Then GoTo NextView

        swDraw.ActivateView vViews(i).Name
        Set swSelData = swSelMgr.CreateSelectData

        If IsArray(vDims) Then
            For j = LBound(vDims) To UBound(vDims)
                Set swDispDim = vDims(j)
                selected = selected + SelectDispDim(swDrawModel, swDispDim, swSelData)
            Next j
        ElseIf IsObject(vDims) Then
            Set swDispDim = vDims
            selected = selected + SelectDispDim(swDrawModel, swDispDim, swSelData)
        End If

        If selected > 0 Then
            swDrawModel.Extension.AlignDimensions _
                swAlignDimensionType_AutoArrange, spacingM
        End If
NextView:
    Next i

    ActivateCurrentSheet swDraw
    swDrawModel.ClearSelection2 True
    On Error GoTo 0
End Sub

Private Function SelectDispDim(swDrawModel As SldWorks.ModelDoc2, _
                               swDispDim As SldWorks.DisplayDimension, _
                               swSelData As SldWorks.SelectData) As Long
    SelectDispDim = 0
    On Error Resume Next
    If swDispDim Is Nothing Then Exit Function

    Dim swAnn As SldWorks.Annotation
    Set swAnn = swDispDim.GetAnnotation
    If Not swAnn Is Nothing Then
        If swAnn.Select3(True, swSelData) Then
            SelectDispDim = 1
            On Error GoTo 0
            Exit Function
        End If
    End If

    Dim selName As String
    selName = swDispDim.GetNameForSelection
    If Len(selName) > 0 Then
        If swDrawModel.Extension.SelectByID2(selName, "DIMENSION", _
                0#, 0#, 0#, True, 0, Nothing, 0) Then
            SelectDispDim = 1
        End If
    End If
    On Error GoTo 0
End Function

' ---------------------------------------------------------------------
' Copy mapped part properties to drawing-level custom properties.
' ---------------------------------------------------------------------
Private Function CopyCustomProps(swPartModel As SldWorks.ModelDoc2, _
                                 swDrawModel As SldWorks.ModelDoc2, _
                                 ByRef missingProps As String) As Long
    Dim names() As String
    names = Split(PROP_MAP, ",")

    Dim tgt As SldWorks.CustomPropertyManager
    Set tgt = swDrawModel.Extension.CustomPropertyManager("")

    Dim i As Long, propName As String, propVal As String, copied As Long
    For i = LBound(names) To UBound(names)
        propName = Trim$(names(i))
        If Len(propName) > 0 Then
            propVal = GetResolvedProp(swPartModel, propName)
            If Len(propVal) > 0 Then
                tgt.Add3 propName, swCustomInfoText, propVal, swCustomPropertyReplaceValue
                copied = copied + 1
            Else
                missingProps = missingProps & IIf(Len(missingProps) > 0, ", ", "") & propName
            End If
        End If
    Next i
    CopyCustomProps = copied
End Function

Private Function GetResolvedProp(swModel As SldWorks.ModelDoc2, propName As String) As String
    Dim cpm As SldWorks.CustomPropertyManager
    Dim valOut As String, resVal As String
    Dim wasResolved As Boolean, linkProp As Boolean

    Set cpm = swModel.Extension.CustomPropertyManager("")
    cpm.Get6 propName, False, valOut, resVal, wasResolved, linkProp
    If Len(resVal) = 0 Then
        Set cpm = swModel.Extension.CustomPropertyManager( _
            swModel.ConfigurationManager.ActiveConfiguration.Name)
        cpm.Get6 propName, False, valOut, resVal, wasResolved, linkProp
    End If
    GetResolvedProp = resVal
End Function

' ---------------------------------------------------------------------
' Save beside the part, honoring OVERWRITE_MODE.
' ---------------------------------------------------------------------
Private Function SaveDrawing(swDrawModel As SldWorks.ModelDoc2, _
                             targetPath As String, _
                             ByRef statusMsg As String) As Boolean
    SaveDrawing = False

    If Len(Dir$(targetPath)) > 0 Then
        Select Case OVERWRITE_MODE
            Case 2
                statusMsg = "NOT saved - a drawing already exists (OVERWRITE_MODE = skip):" & _
                            vbCrLf & targetPath & vbCrLf & "The new drawing is left open unsaved."
                Exit Function
            Case 0
                If MsgBox("A drawing already exists:" & vbCrLf & targetPath & vbCrLf & vbCrLf & _
                          "Overwrite it?", vbYesNo + vbQuestion, "AutoDrawing") = vbNo Then
                    statusMsg = "NOT saved - existing drawing kept. The new drawing is left " & _
                                "open unsaved (use Save As to keep it elsewhere)."
                    Exit Function
                End If
            Case Else
        End Select
    End If

    Dim errs As Long, warns As Long
    If swDrawModel.Extension.SaveAs3(targetPath, swSaveAsCurrentVersion, _
                                     swSaveAsOptions_Silent, Nothing, Nothing, _
                                     errs, warns) Then
        statusMsg = "Saved: " & targetPath
        SaveDrawing = True
    Else
        statusMsg = "SAVE FAILED (" & DescribeSaveError(errs) & "): " & targetPath & _
                    vbCrLf & "The drawing is left open - save it manually."
    End If
End Function

Private Function DescribeSaveError(errs As Long) As String
    Select Case errs
        Case swGenericSaveError:      DescribeSaveError = "generic save error"
        Case swReadOnlySaveError:     DescribeSaveError = "file is read-only"
        Case swFileLockError:         DescribeSaveError = "file is locked by another process"
        Case swFileNameEmpty:         DescribeSaveError = "empty file name"
        Case Else:                    DescribeSaveError = "error code " & CStr(errs)
    End Select
End Function

Private Function InchesToMeters(v As Double) As Double
    InchesToMeters = v * IN_TO_M
End Function

Private Function BuildDrawingPath(partPath As String) As String
    BuildDrawingPath = Left$(partPath, InStrRev(partPath, ".") - 1) & ".SLDDRW"
End Function
