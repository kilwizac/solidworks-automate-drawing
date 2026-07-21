Attribute VB_Name = "AutoDrawing"
Option Explicit

' =====================================================================
'  AutoDrawing - SolidWorks 2025 drawing automation (parts only)
'
'  Run with a saved part (.SLDPRT) active. Creates a drawing from the
'  default drawing template: Front / Top / Right + Isometric views,
'  auto-scaled to a standard scale and centered, model dimensions
'  inserted and auto-arranged, part custom properties copied to the
'  drawing, then saved as <PartName>.SLDDRW beside the part.
'
'  !!! ALL SolidWorks API lengths are METERS, regardless of document
'  !!! units. Inch config values below are converted at the boundary
'  !!! via InchesToMeters(). Never pass raw inches to the API.
' =====================================================================

' ------------------------------ CONFIG -------------------------------
' Full path to a .drwdot drawing template. Blank = the system default
' template (System Options > Default Templates).
Private Const TEMPLATE_OVERRIDE As String = ""

' False (recommended): keep the template's own sheet size, so its title
' block stays in the right place. True: force the sheet to ANSI B
' (17 x 11 in) regardless of template - only sensible if the template's
' sheet format is already B-size.
Private Const FORCE_PAPER_B As Boolean = False

' Sheet layout, in inches of paper.
Private Const MARGIN_IN As Double = 0.5          ' left / right / top margin
Private Const MARGIN_BOTTOM_IN As Double = 2#    ' larger, to clear the title block
Private Const GAP_IN As Double = 1#              ' gap between adjacent views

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

' Force the new drawing to IPS units (inches) even if the default
' drawing template is metric.
Private Const FORCE_INCH_UNITS As Boolean = True
' ---------------------------- END CONFIG -----------------------------

Private Const IN_TO_M As Double = 0.0254

' View index order used throughout: 0=Front, 1=Top, 2=Right, 3=Iso
Private Const VI_FRONT As Long = 0
Private Const VI_TOP As Long = 1
Private Const VI_RIGHT As Long = 2
Private Const VI_ISO As Long = 3

Public Sub Main()
    Dim stepName As String
    On Error GoTo ErrHandler

    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swPart As SldWorks.PartDoc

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
    Set swDrawModel = swApp.NewDocument(tplPath, swDwgPaperBsize, _
                                        InchesToMeters(17#), InchesToMeters(11#))
    If swDrawModel Is Nothing Then
        MsgBox "Failed to create a drawing from template:" & vbCrLf & tplPath, _
               vbExclamation, "AutoDrawing"
        Exit Sub
    End If
    Set swDraw = swDrawModel

    If FORCE_INCH_UNITS Then
        swDrawModel.SetUserPreferenceIntegerValue swUnitSystem, swUnitSystem_IPS
    End If

    ' --- Sheet size, scale, third angle ------------------------------
    stepName = "setting up the sheet"
    Dim sheetW As Double, sheetH As Double
    Dim scaleNum As Double, scaleDen As Double
    If Not SetupSheet(swDraw, pW, pH, pD, pDiag, sheetW, sheetH, scaleNum, scaleDen) Then
        MsgBox "The part is too large for the sheet even at the smallest " & _
               "preferred scale. Adjust PREFERRED_SCALES or use a larger template.", _
               vbExclamation, "AutoDrawing"
        Exit Sub
    End If
    Dim sc As Double
    sc = scaleNum / scaleDen

    ' --- Place views --------------------------------------------------
    stepName = "placing views"
    Dim pts(3, 1) As Double
    ComputeViewCenters pW, pH, pD, pDiag, sc, sheetW, sheetH, pts

    Dim vViews(3) As SldWorks.View
    Dim failedView As String
    If Not PlaceViews(swDraw, swDrawModel, partPath, pts, vViews, failedView) Then
        MsgBox "Failed to place the " & failedView & " drawing view.", _
               vbExclamation, "AutoDrawing"
        Exit Sub
    End If
    SetIsoDisplay vViews(VI_ISO), sc

    stepName = "centering views"
    CenterViewsPass swDrawModel, vViews, sheetW, sheetH

    ' --- Dimensions ---------------------------------------------------
    stepName = "inserting model dimensions"
    Dim dimCount As Long
    dimCount = InsertDims(swDraw, swDrawModel, vViews)

    stepName = "arranging dimensions"
    ArrangeDims swDraw, swDrawModel, vViews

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
    Dim msg As String
    msg = "Drawing created for:" & vbCrLf & partPath & vbCrLf & vbCrLf & _
          "Sheet scale: " & CStr(scaleNum) & ":" & CStr(scaleDen) & vbCrLf & _
          "Dimensions inserted: " & CStr(dimCount) & _
          IIf(dimCount = 0, "  (no dimensions marked for drawing?)", "") & vbCrLf & _
          "Properties copied: " & CStr(propCount)
    If Len(missingProps) > 0 Then
        msg = msg & vbCrLf & "Missing part properties: " & missingProps
    End If
    msg = msg & vbCrLf & vbCrLf & saveMsg & vbCrLf & vbCrLf & _
          "Review dimension placement - some manual cleanup is expected."
    MsgBox msg, IIf(saved, vbInformation, vbExclamation), "AutoDrawing"
    Exit Sub

ErrHandler:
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
    pW = vBox(3) - vBox(0)   ' X extent -> width  (Front/Top view width)
    pH = vBox(4) - vBox(1)   ' Y extent -> height (Front/Right view height)
    pD = vBox(5) - vBox(2)   ' Z extent -> depth  (Top height / Right width)
    If pW < 0.000001 And pH < 0.000001 And pD < 0.000001 Then Exit Function
    GetPartExtents = True
End Function

' ---------------------------------------------------------------------
' Sheet setup: read actual sheet size, compute + snap the scale, then
' apply scale and third-angle projection via Sheet::SetProperties2.
' Must run BEFORE views are placed so they adopt the sheet scale.
' ---------------------------------------------------------------------
Private Function SetupSheet(swDraw As SldWorks.DrawingDoc, _
                            pW As Double, pH As Double, pD As Double, pDiag As Double, _
                            ByRef sheetW As Double, ByRef sheetH As Double, _
                            ByRef scaleNum As Double, ByRef scaleDen As Double) As Boolean
    SetupSheet = False

    Dim swSheet As SldWorks.Sheet
    Set swSheet = swDraw.GetCurrentSheet

    Dim vProps As Variant
    vProps = swSheet.GetProperties
    Dim paperSize As Long, templateIn As Long
    paperSize = CLng(vProps(0))
    templateIn = CLng(vProps(1))
    sheetW = CDbl(vProps(5))
    sheetH = CDbl(vProps(6))

    If FORCE_PAPER_B Then
        paperSize = swDwgPaperBsize
        sheetW = InchesToMeters(17#)
        sheetH = InchesToMeters(11#)
    ElseIf sheetW <= 0 Or sheetH <= 0 Then
        ' Standard paper sizes report 0 x 0; map the enum to real dims.
        PaperSizeDims paperSize, sheetW, sheetH
        If sheetW <= 0 Then Exit Function
    End If

    ' Usable area between margins; the fixed inter-view gap is paper
    ' distance, so subtract it before solving for scale.
    Dim availW As Double, availH As Double
    availW = sheetW - 2# * InchesToMeters(MARGIN_IN)
    availH = sheetH - InchesToMeters(MARGIN_IN) - InchesToMeters(MARGIN_BOTTOM_IN)
    If availW - InchesToMeters(GAP_IN) <= 0 Or availH - InchesToMeters(GAP_IN) <= 0 Then Exit Function

    ' Layout footprint (unscaled model meters): 2 x 2 grid.
    ' Columns: Front/Top width = W ; Right/Iso width = max(D, diag) = diag
    ' Rows:    Front/Right height = H ; Top/Iso height = max(D, diag) = diag
    Dim rawScale As Double, sW As Double, sH As Double
    sW = (availW - InchesToMeters(GAP_IN)) / (pW + pDiag)
    sH = (availH - InchesToMeters(GAP_IN)) / (pH + pDiag)
    rawScale = IIf(sW < sH, sW, sH)
    If rawScale <= 0 Then Exit Function

    SnapToPreferredScale rawScale, scaleNum, scaleDen

    ' FirstAngle:=False -> third-angle projection. (Sub in the VBA type
    ' library - call as a statement, no return value to check.)
    swSheet.SetProperties2 paperSize, templateIn, scaleNum, scaleDen, _
                           False, sheetW, sheetH, False

    SetupSheet = True
End Function

' Landscape dimensions for standard paper size enums (meters).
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

' Largest preferred scale that still fits (<= rawScale); clamped to the
' smallest entry if nothing fits.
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
        If n / d <= rawScale Then Exit Sub   ' first (largest) fit wins
    Next i
    ' Fell through: even the smallest scale doesn't fit - use it anyway.
End Sub

' ---------------------------------------------------------------------
' View centers (sheet meters) for the 2 x 2 grid, group-centered in the
' usable area. pts(i, 0/1) = x/y of view center, i per VI_* constants.
' ---------------------------------------------------------------------
Private Sub ComputeViewCenters(pW As Double, pH As Double, pD As Double, pDiag As Double, _
                               sc As Double, sheetW As Double, sheetH As Double, _
                               ByRef pts() As Double)
    Dim gapM As Double
    gapM = InchesToMeters(GAP_IN)

    Dim col1 As Double, col2 As Double, row1 As Double, row2 As Double
    col1 = pW * sc                 ' Front / Top width
    col2 = pDiag * sc              ' Right / Iso column (diag >= D)
    row1 = pH * sc                 ' Front / Right height
    row2 = pDiag * sc              ' Top / Iso row (diag >= D)

    Dim availW As Double, availH As Double
    availW = sheetW - 2# * InchesToMeters(MARGIN_IN)
    availH = sheetH - InchesToMeters(MARGIN_IN) - InchesToMeters(MARGIN_BOTTOM_IN)

    Dim startX As Double, startY As Double
    startX = InchesToMeters(MARGIN_IN) + (availW - (col1 + gapM + col2)) / 2#
    startY = InchesToMeters(MARGIN_BOTTOM_IN) + (availH - (row1 + gapM + row2)) / 2#

    pts(VI_FRONT, 0) = startX + col1 / 2#
    pts(VI_FRONT, 1) = startY + row1 / 2#
    pts(VI_RIGHT, 0) = startX + col1 + gapM + col2 / 2#
    pts(VI_RIGHT, 1) = pts(VI_FRONT, 1)                    ' aligned with Front
    pts(VI_TOP, 0) = pts(VI_FRONT, 0)                      ' aligned with Front
    pts(VI_TOP, 1) = startY + row1 + gapM + row2 / 2#
    pts(VI_ISO, 0) = pts(VI_RIGHT, 0)
    pts(VI_ISO, 1) = pts(VI_TOP, 1)
End Sub

' ---------------------------------------------------------------------
' Front + Iso as named model views; Top + Right preferably as projected
' children of Front (they stay aligned with Front if moved later). If
' projection fails - CreateUnfoldedViewAt3 is finicky about selection -
' fall back to independent named *Top / *Right views, which have the
' correct third-angle orientation, just no parent alignment.
' ---------------------------------------------------------------------
Private Function PlaceViews(swDraw As SldWorks.DrawingDoc, _
                            swDrawModel As SldWorks.ModelDoc2, _
                            partPath As String, pts() As Double, _
                            ByRef vViews() As SldWorks.View, _
                            ByRef failedView As String) As Boolean
    PlaceViews = False

    Set vViews(VI_FRONT) = swDraw.CreateDrawViewFromModelView3( _
        partPath, "*Front", pts(VI_FRONT, 0), pts(VI_FRONT, 1), 0#)
    If vViews(VI_FRONT) Is Nothing Then failedView = "Front": Exit Function

    Set vViews(VI_TOP) = ProjectOrNamed(swDraw, swDrawModel, vViews(VI_FRONT), _
        partPath, "*Top", pts(VI_TOP, 0), pts(VI_TOP, 1))
    If vViews(VI_TOP) Is Nothing Then failedView = "Top": Exit Function

    Set vViews(VI_RIGHT) = ProjectOrNamed(swDraw, swDrawModel, vViews(VI_FRONT), _
        partPath, "*Right", pts(VI_RIGHT, 0), pts(VI_RIGHT, 1))
    If vViews(VI_RIGHT) Is Nothing Then failedView = "Right": Exit Function

    Set vViews(VI_ISO) = swDraw.CreateDrawViewFromModelView3( _
        partPath, "*Isometric", pts(VI_ISO, 0), pts(VI_ISO, 1), 0#)
    If vViews(VI_ISO) Is Nothing Then failedView = "Isometric": Exit Function

    swDrawModel.ClearSelection2 True
    PlaceViews = True
End Function

' Projected child view of parentView at (x, y); falls back to an
' independent named model view if the projection fails.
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

' Select a drawing view by name at its real center coordinates -
' selecting at (0,0,0) is unreliable for DRAWINGVIEW on some installs.
Private Function SelectViewAt(swDrawModel As SldWorks.ModelDoc2, _
                              swView As SldWorks.View) As Boolean
    Dim vPos As Variant
    vPos = swView.Position
    swDrawModel.ClearSelection2 True
    SelectViewAt = swDrawModel.Extension.SelectByID2( _
        swView.Name, "DRAWINGVIEW", CDbl(vPos(0)), CDbl(vPos(1)), 0#, _
        False, 0, Nothing, 0)
End Function

' ---------------------------------------------------------------------
' Iso display mode (HLR or shaded-with-edges) and optional iso scale.
' Best-effort: display tweaks never abort the run.
' ---------------------------------------------------------------------
Private Sub SetIsoDisplay(swIsoView As SldWorks.View, sc As Double)
    On Error Resume Next
    If ISO_SHADED Then
        swIsoView.SetDisplayMode3 False, swSHADED_EDGES, False, True
    Else
        swIsoView.SetDisplayMode3 False, swHIDDEN, False, True   ' hidden lines removed
    End If
    If ISO_SCALE_FACTOR <> 1# Then
        swIsoView.UseSheetScale = False
        swIsoView.ScaleDecimal = sc * ISO_SCALE_FACTOR
    End If
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------
' Refinement pass: shift all views by one common delta so the group of
' actual view outlines is centered in the usable area. Run BEFORE
' dimension insertion (outlines grow once dimensions exist). Children
' clamp off-axis movement themselves, so a uniform delta is safe.
' ---------------------------------------------------------------------
Private Sub CenterViewsPass(swDrawModel As SldWorks.ModelDoc2, _
                            vViews() As SldWorks.View, _
                            sheetW As Double, sheetH As Double)
    On Error Resume Next   ' cosmetic pass - never abort the run

    Dim minX As Double, minY As Double, maxX As Double, maxY As Double
    minX = 1E+30: minY = 1E+30: maxX = -1E+30: maxY = -1E+30

    Dim i As Long, vOutline As Variant
    For i = VI_FRONT To VI_ISO
        vOutline = vViews(i).GetOutline
        If Not IsEmpty(vOutline) Then
            If vOutline(0) < minX Then minX = vOutline(0)
            If vOutline(1) < minY Then minY = vOutline(1)
            If vOutline(2) > maxX Then maxX = vOutline(2)
            If vOutline(3) > maxY Then maxY = vOutline(3)
        End If
    Next i
    If maxX < minX Then Exit Sub

    Dim targetCx As Double, targetCy As Double
    targetCx = InchesToMeters(MARGIN_IN) + _
               (sheetW - 2# * InchesToMeters(MARGIN_IN)) / 2#
    targetCy = InchesToMeters(MARGIN_BOTTOM_IN) + _
               (sheetH - InchesToMeters(MARGIN_IN) - InchesToMeters(MARGIN_BOTTOM_IN)) / 2#

    Dim dx As Double, dy As Double
    dx = targetCx - (minX + maxX) / 2#
    dy = targetCy - (minY + maxY) / 2#
    If Abs(dx) < 0.0005 And Abs(dy) < 0.0005 Then Exit Sub   ' < 0.5 mm - skip

    ' Parent (Front) first so children follow, then the rest.
    Dim vPos As Variant
    For i = VI_FRONT To VI_ISO
        vPos = vViews(i).Position
        vPos(0) = vPos(0) + dx
        vPos(1) = vPos(1) + dy
        vViews(i).Position = vPos
    Next i

    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------
' Insert dimensions marked for drawing, per view, Front -> Top -> Right
' (Front first captures the majority; DuplicateDims:=True ELIMINATES
' duplicates, so later views skip dims already shown - this is the
' dedup mechanism). Iso is skipped: dims on iso views are nonstandard.
' A view must be selected, or InsertModelAnnotations3 hits every view.
' ---------------------------------------------------------------------
Private Function InsertDims(swDraw As SldWorks.DrawingDoc, _
                            swDrawModel As SldWorks.ModelDoc2, _
                            vViews() As SldWorks.View) As Long
    Dim order As Variant
    order = Array(VI_FRONT, VI_TOP, VI_RIGHT)

    Dim total As Long, i As Long
    Dim vAnns As Variant
    For i = LBound(order) To UBound(order)
        ' Activate FIRST, then select: activating a view clears the
        ' selection, and with AllViews:=False an empty selection means
        ' nothing gets inserted at all.
        swDraw.ActivateView vViews(order(i)).Name
        If SelectViewAt(swDrawModel, vViews(order(i))) Then
            vAnns = swDraw.InsertModelAnnotations3( _
                swImportModelItemsFromEntireModel, _
                swInsertDimensionsMarkedForDrawing, _
                False, True, False, False)   ' AllViews:=False, eliminate duplicate dims
            total = total + AnnCount(vAnns)
        End If
    Next i

    ' Fallback: if the per-view passes yielded nothing, try one
    ' whole-sheet insertion (SolidWorks picks the view per dimension).
    If total = 0 Then
        swDrawModel.ClearSelection2 True
        vAnns = swDraw.InsertModelAnnotations3( _
            swImportModelItemsFromEntireModel, _
            swInsertDimensionsMarkedForDrawing, _
            True, True, False, False)        ' AllViews:=True
        total = total + AnnCount(vAnns)
    End If

    ' Leave view-edit mode ("Editing Drawing ViewN") behind.
    Dim swSheet As SldWorks.Sheet
    Set swSheet = swDraw.GetCurrentSheet
    swDraw.ActivateSheet swSheet.GetName

    swDrawModel.ClearSelection2 True
    InsertDims = total
End Function

Private Function AnnCount(vAnns As Variant) As Long
    AnnCount = 0
    If Not IsEmpty(vAnns) Then
        If IsArray(vAnns) Then AnnCount = UBound(vAnns) - LBound(vAnns) + 1
    End If
End Function

' ---------------------------------------------------------------------
' Auto-arrange inserted dimensions per view (spacing/stacking cleanup).
' Best-effort - equivalent of Tools > Dimensions > Auto Arrange; some
' manual tidying afterwards is expected.
' ---------------------------------------------------------------------
Private Sub ArrangeDims(swDraw As SldWorks.DrawingDoc, _
                        swDrawModel As SldWorks.ModelDoc2, _
                        vViews() As SldWorks.View)
    On Error Resume Next   ' cosmetic pass - never abort the run

    Dim i As Long, j As Long
    Dim vDims As Variant
    Dim swDispDim As SldWorks.DisplayDimension
    Dim swAnn As SldWorks.Annotation
    Dim selected As Long

    For i = VI_FRONT To VI_RIGHT   ' Front, Top, Right (no dims on Iso)
        swDrawModel.ClearSelection2 True
        selected = 0
        vDims = vViews(i).GetDisplayDimensions
        If Not IsEmpty(vDims) Then
            For j = LBound(vDims) To UBound(vDims)
                Set swDispDim = vDims(j)
                Set swAnn = swDispDim.GetAnnotation
                If Not swAnn Is Nothing Then
                    If swAnn.Select3(True, Nothing) Then selected = selected + 1
                End If
            Next j
            If selected > 0 Then
                swDrawModel.Extension.AlignDimensions swAlignDimensionType_AutoArrange, _
                                                     InchesToMeters(0.375)
            End If
        End If
    Next i
    swDrawModel.ClearSelection2 True

    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------
' Copy mapped part properties to drawing-level custom properties.
' ($PRPSHEET: title-block notes already resolve from the model in the
' first placed view; the copy also makes $PRP: links and PDM work.)
' Returns the number copied; missing source props are listed, not fatal.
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

' Resolved property value: custom tab first, then the active
' configuration. Resolved (not raw) so "SW-Mass@..." etc. evaluate.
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
' Save beside the part, honoring OVERWRITE_MODE. Returns True if saved;
' statusMsg always describes the outcome for the summary dialog.
' ---------------------------------------------------------------------
Private Function SaveDrawing(swDrawModel As SldWorks.ModelDoc2, _
                             targetPath As String, _
                             ByRef statusMsg As String) As Boolean
    SaveDrawing = False

    If Len(Dir$(targetPath)) > 0 Then
        Select Case OVERWRITE_MODE
            Case 2   ' skip
                statusMsg = "NOT saved - a drawing already exists (OVERWRITE_MODE = skip):" & _
                            vbCrLf & targetPath & vbCrLf & "The new drawing is left open unsaved."
                Exit Function
            Case 0   ' prompt
                If MsgBox("A drawing already exists:" & vbCrLf & targetPath & vbCrLf & vbCrLf & _
                          "Overwrite it?", vbYesNo + vbQuestion, "AutoDrawing") = vbNo Then
                    statusMsg = "NOT saved - existing drawing kept. The new drawing is left " & _
                                "open unsaved (use Save As to keep it elsewhere)."
                    Exit Function
                End If
            Case Else ' 1 = overwrite silently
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

' ------------------------------ helpers ------------------------------
Private Function InchesToMeters(v As Double) As Double
    InchesToMeters = v * IN_TO_M
End Function

Private Function BuildDrawingPath(partPath As String) As String
    BuildDrawingPath = Left$(partPath, InStrRev(partPath, ".") - 1) & ".SLDDRW"
End Function
