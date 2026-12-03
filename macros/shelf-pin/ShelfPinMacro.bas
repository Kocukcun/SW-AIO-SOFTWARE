Attribute VB_Name = "ShelfPinMacro"
Option Explicit

' =============================================================================
' SolidWorks Multi-Body Woodworking Macro: Adjustable Shelf Pin Hole Generator
' =============================================================================
' Purpose:
'   Automatically drills System-32 adjustable shelf pin columns on a vertical
'   side panel AND the matching anti-slip retaining stud holes on the underside
'   of an adjustable shelf inside a Multi-Body Part (.SLDPRT).
'
' Default Hardware Specification (Locking Shelf Support Pin):
'   - Side Panel Pin Holes  : Dia 5.0 mm x Depth 8.5 mm (for 7.3 mm peg; safe
'                             for double-sided drilling on 18 mm middle dividers)
'                             Vertical center offset = 1.0 mm BELOW shelf bottom
'                             Adjustment grid: System-32 (32.0 mm pitch),
'                             2 steps above + nominal + 2 steps below (5 holes/col)
'   - Shelf Bottom Holes    : Dia 5.0 mm x Depth 7.0 mm (for Dia 4.8 x 5.0 mm stud)
'                             Setback = 10.0 mm from side panel inner face
'
' Usage:
'   1. Open a Multi-Body Part (.SLDPRT).
'   2. Select TWO planar faces (hold Ctrl):
'        - Selection 1: BOTTOM flat face of the adjustable SHELF (where the
'                       Dia 5.0 mm retaining stud holes go).
'        - Selection 2: INNER flat face of the SIDE PANEL (where the Dia 5.0 mm
'                       adjustable shelf pin column goes).
'   3. Run this macro (main).
' =============================================================================

' ---- Unit Conversion --------------------------------------------------------
Private Const MM_TO_M As Double = 0.001
Private Const M_TO_MM As Double = 1000#

' ---- Hardware Dimensions (mm) -----------------------------------------------
' Side Panel Adjustable Pin Holes (Body B - Host Face)
Private Const SIDE_PIN_DIA_MM As Double = 5#
Private Const SIDE_PIN_DEPTH_MM As Double = 8.5      ' 7.3 mm peg + 1.2 mm clearance (safe for 18 mm dividers)
Private Const SIDE_PIN_Z_OFFSET_MM As Double = 1#    ' Pin center is 1.0 mm BELOW shelf bottom face

' Shelf Underside Retaining Stud Holes (Body A - Shelf Bottom Face)
Private Const SHELF_HOLE_DIA_MM As Double = 5#       ' For Dia 4.8 mm locking stud
Private Const SHELF_HOLE_DEPTH_MM As Double = 7#     ' For 5.0 mm stud height (+2.0 mm clearance)
Private Const SHELF_HOLE_SETBACK_MM As Double = 10#  ' Center distance from side panel face

' ---- Layout & System-32 Adjustment Grid (mm) --------------------------------
Private Const EDGE_MARGIN_MM As Double = 50#         ' Front/back setback along shelf depth
Private Const SHORT_EDGE_MARGIN_MM As Double = 37#   ' Margin used for narrow shelves (< 150 mm)
Private Const STEP_PITCH_MM As Double = 32#          ' System-32 vertical hole pitch
Private Const STEPS_ABOVE As Long = 2                ' Extra adjustment holes above shelf position
Private Const STEPS_BELOW As Long = 2                ' Extra adjustment holes below shelf position
Private Const VERTICAL_EDGE_CLEARANCE_MM As Double = 25# ' Min distance from side panel top/bottom edges

' ---- Tolerances & Behavior --------------------------------------------------
Private Const MAX_SIDE_GAP_MM As Double = 3#         ' Max allowed clearance gap between shelf edge and side panel
Private Const NORMAL_TOL As Double = 0.01            ' Dot-product tolerance for perpendicular check
Private Const SHOW_CONFIRMATION_DIALOG As Boolean = True

' ---- SolidWorks Constants ---------------------------------------------------
Private Const SW_DOC_PART As Long = 1
Private Const SW_SEL_FACES As Long = 2
Private Const SW_END_COND_BLIND As Long = 0
Private Const SW_START_SKETCH_PLANE As Long = 0
Private Const FEATURE_SCOPE_BODY_MARK As Long = 8

' ---- Geometry Container -----------------------------------------------------
Private Type ShelfJointInfo
    ShelfBody As SldWorks.Body2       ' Adjustable shelf (receives underside retaining holes)
    SideBody As SldWorks.Body2        ' Vertical side panel (receives adjustable pin columns)
    ShelfBottomFace As SldWorks.Face2 ' Selected bottom face on ShelfBody
    SideFace As SldWorks.Face2        ' Selected inner face on SideBody
    NShelf(2) As Double               ' Outward unit normal of ShelfBottomFace (points downward)
    NSide(2) As Double                ' Outward unit normal of SideFace (points toward shelf)
    UAxis(2) As Double                ' Unit vector along shelf depth (front-to-back)
    Origin(2) As Double               ' Point on intersection line of ShelfBottomFace and SideFace planes
    UMin As Double                    ' Start of shelf/side overlap along UAxis (m)
    UMax As Double                    ' End of shelf/side overlap along UAxis (m)
    ShelfDepth As Double              ' UMax - UMin (m)
    VMinSide As Double                ' SideFace min extent along +NShelf (m)
    VMaxSide As Double                ' SideFace max extent along +NShelf (m)
End Type

' =============================================================================
' Entry Point
' =============================================================================
Public Sub main()
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swPart As SldWorks.PartDoc
    Dim swSelMgr As SldWorks.SelectionMgr

    On Error GoTo ErrHandler

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        MsgBox "No active SolidWorks document found.", vbExclamation, "Shelf Pin Generator"
        Exit Sub
    End If

    If swModel.GetType <> SW_DOC_PART Then
        MsgBox "This macro requires an active Multi-Body Part (.SLDPRT) document.", vbExclamation, "Shelf Pin Generator"
        Exit Sub
    End If

    Set swPart = swModel
    Set swSelMgr = swModel.SelectionManager

    If swSelMgr.GetSelectedObjectCount2(-1) <> 2 Then
        MsgBox "Please select exactly TWO planar faces (hold Ctrl):" & vbCrLf & vbCrLf & _
               "1. BOTTOM flat face of the adjustable SHELF (for Dia 5 mm retaining holes)." & vbCrLf & _
               "2. INNER flat face of the SIDE PANEL (for Dia 5 mm adjustable pin columns).", _
               vbInformation, "Shelf Pin Generator"
        Exit Sub
    End If

    If swSelMgr.GetSelectedObjectType3(1, -1) <> SW_SEL_FACES Or _
       swSelMgr.GetSelectedObjectType3(2, -1) <> SW_SEL_FACES Then
        MsgBox "Both selections must be planar faces.", vbExclamation, "Shelf Pin Generator"
        Exit Sub
    End If

    Dim swFace1 As SldWorks.Face2
    Dim swFace2 As SldWorks.Face2
    Set swFace1 = swSelMgr.GetSelectedObject6(1, -1)
    Set swFace2 = swSelMgr.GetSelectedObject6(2, -1)

    Dim info As ShelfJointInfo
    Dim errMsg As String
    If Not AnalyzeShelfJoint(swFace1, swFace2, info, errMsg) Then
        MsgBox "Cannot process shelf joint:" & vbCrLf & vbCrLf & errMsg, vbExclamation, "Shelf Pin Generator"
        Exit Sub
    End If

    ' Compute front/back column positions along UAxis
    Dim colU() As Double
    Dim colCount As Long
    ComputePinColumns info.UMin, info.UMax, colU, colCount

    If colCount = 0 Then
        MsgBox "Shelf depth (" & Format$(info.ShelfDepth * M_TO_MM, "0.0") & " mm) is too short for shelf pins.", _
               vbExclamation, "Shelf Pin Generator"
        Exit Sub
    End If

    ' Compute valid vertical pin levels along +NShelf (clamped to side panel bounds)
    Dim rowV() As Double
    Dim rowCount As Long
    ComputePinLevels info.VMinSide, info.VMaxSide, rowV, rowCount

    If rowCount = 0 Then
        MsgBox "No valid vertical shelf pin positions fit inside the side panel bounds.", _
               vbExclamation, "Shelf Pin Generator"
        Exit Sub
    End If

    If SHOW_CONFIRMATION_DIALOG Then
        Dim summary As String
        summary = "Adjustable shelf joint detected:" & vbCrLf & vbCrLf & _
                  "  Shelf Depth         : " & Format$(info.ShelfDepth * M_TO_MM, "0.0") & " mm" & vbCrLf & _
                  "  Pin Columns (F/B)   : " & CStr(colCount) & vbCrLf & _
                  "  Side Panel Holes    : " & CStr(colCount * rowCount) & " (" & CStr(rowCount) & " levels x " & CStr(colCount) & _
                  " cols, D" & SIDE_PIN_DIA_MM & "x" & SIDE_PIN_DEPTH_MM & ", pitch " & STEP_PITCH_MM & " mm, Z-off " & SIDE_PIN_Z_OFFSET_MM & " mm)" & vbCrLf & _
                  "  Shelf Bottom Holes  : " & CStr(colCount) & " (D" & SHELF_HOLE_DIA_MM & "x" & SHELF_HOLE_DEPTH_MM & _
                  ", setback " & SHELF_HOLE_SETBACK_MM & " mm)" & vbCrLf & vbCrLf & _
                  "Proceed with drilling holes?"

        If MsgBox(summary, vbYesNo + vbQuestion, "Shelf Pin Generator") <> vbYes Then
            Exit Sub
        End If
    End If

    Dim setIdx As Long
    setIdx = GetNextShelfIndex(swPart)

    swModel.Extension.StartRecordingUndoObject

    Dim ok As Boolean
    ok = BuildShelfPinHoles(swApp, swModel, swPart, info, colU, colCount, rowV, rowCount, setIdx, errMsg)

    swModel.Extension.FinishRecordingUndoObject2 "Shelf Pin Set S" & CStr(setIdx), False

    If Not ok Then
        MsgBox "An error occurred while creating holes:" & vbCrLf & vbCrLf & errMsg & vbCrLf & vbCrLf & _
               "You can press Ctrl+Z to undo the operation.", vbCritical, "Shelf Pin Generator"
        Exit Sub
    End If

    swModel.ClearSelection2 True
    swModel.EditRebuild3

    MsgBox "Shelf Pin Set S" & CStr(setIdx) & " completed: " & CStr(colCount * rowCount) & _
           " side panel hole(s) and " & CStr(colCount) & " shelf bottom hole(s) drilled.", _
           vbInformation, "Shelf Pin Generator"
    Exit Sub

ErrHandler:
    Dim errNum As Long
    Dim errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    If Not swModel Is Nothing Then
        swModel.Extension.FinishRecordingUndoObject2 "Shelf Pin Set (Aborted)", False
    End If
    MsgBox "Unexpected error (" & CStr(errNum) & "): " & errDesc, vbCritical, "Shelf Pin Generator"
End Sub

' =============================================================================
' Joint Geometry Analysis
' =============================================================================
Private Function AnalyzeShelfJoint( _
    ByVal swShelfFace As SldWorks.Face2, _
    ByVal swSideFace As SldWorks.Face2, _
    ByRef info As ShelfJointInfo, _
    ByRef errMsg As String) As Boolean

    AnalyzeShelfJoint = False

    Dim swShelfBody As SldWorks.Body2
    Dim swSideBody As SldWorks.Body2
    Set swShelfBody = swShelfFace.GetBody
    Set swSideBody = swSideFace.GetBody

    If swShelfBody Is Nothing Or swSideBody Is Nothing Then
        errMsg = "Could not resolve solid bodies from the selected faces."
        Exit Function
    End If

    If swShelfBody.Name = swSideBody.Name Then
        errMsg = "Both selected faces belong to the same solid body (" & swShelfBody.Name & ")." & vbCrLf & _
                 "Please select faces on the shelf and the side panel."
        Exit Function
    End If

    Dim nShelf(2) As Double
    Dim nSide(2) As Double
    Dim pShelf(2) As Double
    Dim pSide(2) As Double

    If Not GetFacePlane(swShelfFace, nShelf, pShelf) Or Not GetFacePlane(swSideFace, nSide, pSide) Then
        errMsg = "Both selected faces must be flat (planar)."
        Exit Function
    End If

    If Abs(VecDot(nShelf, nSide)) > NORMAL_TOL Then
        errMsg = "Selected faces are not perpendicular (90 degrees)." & vbCrLf & _
                 "Selection 1 must be the shelf bottom face, and Selection 2 must be the side panel inner face."
        Exit Function
    End If

    Dim uAxis(2) As Double
    VecCross nShelf, nSide, uAxis
    VecNormalize uAxis

    Dim dShelf As Double
    Dim dSide As Double
    dShelf = VecDot(pShelf, nShelf)
    dSide = VecDot(pSide, nSide)

    Dim origin(2) As Double
    origin(0) = dShelf * nShelf(0) + dSide * nSide(0)
    origin(1) = dShelf * nShelf(1) + dSide * nSide(1)
    origin(2) = dShelf * nShelf(2) + dSide * nSide(2)

    ' Verify shelf lies on the +nSide side of SideFace within MAX_SIDE_GAP_MM
    Dim gMin As Double
    Dim gMax As Double
    If Not GetFaceSpanAlongAxis(swShelfFace, origin, nSide, gMin, gMax) Then
        errMsg = "Could not measure shelf boundary."
        Exit Function
    End If

    Dim maxGapM As Double
    maxGapM = MAX_SIDE_GAP_MM * MM_TO_M
    If gMin < -0.0005 Or gMin > maxGapM Then
        errMsg = "Shelf edge is not adjacent to the selected side panel face (gap = " & _
                 Format$(gMin * M_TO_MM, "0.0") & " mm, max allowed = " & MAX_SIDE_GAP_MM & " mm)." & vbCrLf & _
                 "Check that Selection 1 is the shelf bottom face and Selection 2 is the facing inner side panel face."
        Exit Function
    End If

    If gMax < ((SHELF_HOLE_SETBACK_MM + 5#) * MM_TO_M) Then
        errMsg = "Shelf width along the side panel normal is too narrow for the " & SHELF_HOLE_SETBACK_MM & " mm hole setback."
        Exit Function
    End If

    ' Compute overlap along UAxis (shelf depth)
    Dim uMinA As Double, uMaxA As Double
    Dim uMinB As Double, uMaxB As Double
    If Not GetFaceSpanAlongAxis(swShelfFace, origin, uAxis, uMinA, uMaxA) Then
        errMsg = "Could not measure shelf depth."
        Exit Function
    End If
    If Not GetFaceSpanAlongAxis(swSideFace, origin, uAxis, uMinB, uMaxB) Then
        errMsg = "Could not measure side panel depth."
        Exit Function
    End If

    Dim ovMin As Double, ovMax As Double
    ovMin = MaxDbl(uMinA, uMinB)
    ovMax = MinDbl(uMaxA, uMaxB)
    If (ovMax - ovMin) <= 0.01 Then
        errMsg = "Selected shelf face and side panel face do not overlap."
        Exit Function
    End If

    ' Measure side panel vertical bounds along +nShelf
    Dim vMinB As Double, vMaxB As Double
    If Not GetFaceSpanAlongAxis(swSideFace, origin, nShelf, vMinB, vMaxB) Then
        errMsg = "Could not measure side panel vertical bounds."
        Exit Function
    End If

    Set info.ShelfBody = swShelfBody
    Set info.SideBody = swSideBody
    Set info.ShelfBottomFace = swShelfFace
    Set info.SideFace = swSideFace

    Dim i As Long
    For i = 0 To 2
        info.NShelf(i) = nShelf(i)
        info.NSide(i) = nSide(i)
        info.UAxis(i) = uAxis(i)
        info.Origin(i) = origin(i)
    Next i

    info.UMin = ovMin
    info.UMax = ovMax
    info.ShelfDepth = ovMax - ovMin
    info.VMinSide = vMinB
    info.VMaxSide = vMaxB

    AnalyzeShelfJoint = True
End Function

' =============================================================================
' Pin Column & Vertical Grid Calculation
' =============================================================================
Private Sub ComputePinColumns( _
    ByVal uMin As Double, _
    ByVal uMax As Double, _
    ByRef outColU() As Double, _
    ByRef outCount As Long)

    Dim depthMM As Double
    depthMM = (uMax - uMin) * M_TO_MM
    outCount = 0

    If depthMM < 60# Then Exit Sub

    If depthMM < 100# Then
        ReDim outColU(0)
        outColU(0) = (uMin + uMax) * 0.5
        outCount = 1
        Exit Sub
    End If

    Dim marginM As Double
    If depthMM < 150# Then
        marginM = SHORT_EDGE_MARGIN_MM * MM_TO_M
    Else
        marginM = EDGE_MARGIN_MM * MM_TO_M
    End If

    ReDim outColU(1)
    outColU(0) = uMin + marginM
    outColU(1) = uMax - marginM
    outCount = 2
End Sub

Private Sub ComputePinLevels( _
    ByVal vMinSide As Double, _
    ByVal vMaxSide As Double, _
    ByRef outRowV() As Double, _
    ByRef outCount As Long)

    Dim clearM As Double
    clearM = VERTICAL_EDGE_CLEARANCE_MM * MM_TO_M

    Dim baseV As Double
    Dim pitchM As Double
    baseV = SIDE_PIN_Z_OFFSET_MM * MM_TO_M
    pitchM = STEP_PITCH_MM * MM_TO_M

    Dim totalCandidates As Long
    totalCandidates = STEPS_ABOVE + 1 + STEPS_BELOW
    ReDim outRowV(totalCandidates - 1)
    outCount = 0

    ' Note: +NShelf points DOWNWARD (away from shelf bottom face).
    '   k < 0 -> above shelf bottom; k = 0 -> nominal pin hole; k > 0 -> below shelf bottom.
    Dim k As Long
    For k = -STEPS_ABOVE To STEPS_BELOW
        Dim v As Double
        v = baseV + CDbl(k) * pitchM
        If v >= (vMinSide + clearM) And v <= (vMaxSide - clearM) Then
            outRowV(outCount) = v
            outCount = outCount + 1
        End If
    Next k

    If outCount > 0 Then
        ReDim Preserve outRowV(outCount - 1)
    End If
End Sub

' =============================================================================
' Hole Feature Creation
' =============================================================================
Private Function BuildShelfPinHoles( _
    ByVal swApp As SldWorks.SldWorks, _
    ByVal swModel As SldWorks.ModelDoc2, _
    ByVal swPart As SldWorks.PartDoc, _
    ByRef info As ShelfJointInfo, _
    ByRef colU() As Double, _
    ByVal colCount As Long, _
    ByRef rowV() As Double, _
    ByVal rowCount As Long, _
    ByVal setIdx As Long, _
    ByRef errMsg As String) As Boolean

    BuildShelfPinHoles = False

    Dim suffix As String
    suffix = "_S" & CStr(setIdx)

    ' 1. Side Panel Adjustable Pin Holes (Dia 5 x 8.5 mm) on SideBody SideFace
    Dim totalSidePts As Long
    totalSidePts = colCount * rowCount
    Dim sidePts() As Double
    ReDim sidePts(totalSidePts - 1, 2)

    Dim idx As Long
    Dim c As Long
    Dim r As Long
    idx = 0
    For c = 0 To colCount - 1
        For r = 0 To rowCount - 1
            ComputePoint3D info.Origin, info.UAxis, colU(c), _
                           info.NSide, 0#, _
                           info.NShelf, rowV(r), sidePts, idx
            idx = idx + 1
        Next r
    Next c

    If Not CreateScopedHoleCut(swApp, swModel, swPart, info.SideFace, info.SideBody, _
                               sidePts, totalSidePts, SIDE_PIN_DIA_MM * 0.5 * MM_TO_M, SIDE_PIN_DEPTH_MM * MM_TO_M, _
                               "SP_Side_D" & CStr(SIDE_PIN_DIA_MM) & suffix, errMsg) Then
        Exit Function
    End If

    ' 2. Shelf Underside Retaining Stud Holes (Dia 5 x 7 mm at 10 mm setback) on ShelfBody ShelfBottomFace
    Dim shelfPts() As Double
    ReDim shelfPts(colCount - 1, 2)
    For c = 0 To colCount - 1
        ComputePoint3D info.Origin, info.UAxis, colU(c), _
                       info.NSide, SHELF_HOLE_SETBACK_MM * MM_TO_M, _
                       info.NShelf, 0#, shelfPts, c
    Next c

    If Not CreateScopedHoleCut(swApp, swModel, swPart, info.ShelfBottomFace, info.ShelfBody, _
                               shelfPts, colCount, SHELF_HOLE_DIA_MM * 0.5 * MM_TO_M, SHELF_HOLE_DEPTH_MM * MM_TO_M, _
                               "SP_Shelf_D" & CStr(SHELF_HOLE_DIA_MM) & suffix, errMsg) Then
        Exit Function
    End If

    BuildShelfPinHoles = True
End Function

Private Function CreateScopedHoleCut( _
    ByVal swApp As SldWorks.SldWorks, _
    ByVal swModel As SldWorks.ModelDoc2, _
    ByVal swPart As SldWorks.PartDoc, _
    ByVal targetFace As SldWorks.Face2, _
    ByVal targetBody As SldWorks.Body2, _
    ByRef points3D() As Double, _
    ByVal pointCount As Long, _
    ByVal radiusM As Double, _
    ByVal depthM As Double, _
    ByVal featName As String, _
    ByRef errMsg As String) As Boolean

    CreateScopedHoleCut = False

    Dim swSketchMgr As SldWorks.SketchManager
    Dim swFeatMgr As SldWorks.FeatureManager
    Dim swSelMgr As SldWorks.SelectionMgr
    Dim swMathUtil As SldWorks.MathUtility

    Set swSketchMgr = swModel.SketchManager
    Set swFeatMgr = swModel.FeatureManager
    Set swSelMgr = swModel.SelectionManager
    Set swMathUtil = swApp.GetMathUtility

    swModel.ClearSelection2 True
    Dim swSketch As SldWorks.Sketch
    Set swSketch = Nothing

    If targetFace.GetSurface.IsPlane Then
        Dim swFaceEnt As SldWorks.Entity
        Set swFaceEnt = targetFace
        If swFaceEnt.Select4(False, Nothing) Then
            swSketchMgr.InsertSketch True
            Set swSketch = swSketchMgr.ActiveSketch
        End If
    End If

    If swSketch Is Nothing Then
        Dim swRefPlane As SldWorks.Feature
        Set swRefPlane = CreateRefPlaneFromFace(swModel, swFeatMgr, targetFace)
        If swRefPlane Is Nothing Then
            errMsg = "Failed to start sketch or create reference plane for feature '" & featName & "'."
            Exit Function
        End If
        swModel.ClearSelection2 True
        swRefPlane.Select2 False, 0
        swModel.BlankRefGeom
        swRefPlane.Select2 False, 0
        swSketchMgr.InsertSketch True
        Set swSketch = swSketchMgr.ActiveSketch
    End If

    If swSketch Is Nothing Then
        errMsg = "Failed to start sketch for feature '" & featName & "'."
        Exit Function
    End If

    Dim swXform As SldWorks.MathTransform
    Set swXform = swSketch.ModelToSketchTransform

    Dim prevAddToDB As Boolean
    Dim prevDisplay As Boolean
    prevAddToDB = swSketchMgr.AddToDB
    prevDisplay = swSketchMgr.DisplayWhenAdded
    swSketchMgr.AddToDB = True
    swSketchMgr.DisplayWhenAdded = False

    Dim i As Long
    For i = 0 To pointCount - 1
        Dim vPt(2) As Double
        vPt(0) = points3D(i, 0)
        vPt(1) = points3D(i, 1)
        vPt(2) = points3D(i, 2)

        Dim swMathPt As SldWorks.MathPoint
        Set swMathPt = swMathUtil.CreatePoint(vPt)
        Set swMathPt = swMathPt.MultiplyTransform(swXform)

        Dim skPt As Variant
        skPt = swMathPt.ArrayData

        swSketchMgr.CreateCircleByRadius skPt(0), skPt(1), 0#, radiusM
    Next i

    swSketchMgr.DisplayWhenAdded = prevDisplay
    swSketchMgr.AddToDB = prevAddToDB

    swSketchMgr.InsertSketch True

    Dim swSketchFeat As SldWorks.Feature
    Set swSketchFeat = swPart.FeatureByPositionReverse(0)
    If swSketchFeat Is Nothing Then
        errMsg = "Could not locate newly created sketch for '" & featName & "'."
        Exit Function
    End If

    Dim swCutFeat As SldWorks.Feature
    Set swCutFeat = ExecuteBodyScopedCut(swModel, swFeatMgr, swSelMgr, swSketchFeat, targetBody, depthM, False)

    If swCutFeat Is Nothing Then
        Set swCutFeat = ExecuteBodyScopedCut(swModel, swFeatMgr, swSelMgr, swSketchFeat, targetBody, depthM, True)
    End If

    If swCutFeat Is Nothing Then
        errMsg = "Extruded cut failed for '" & featName & "' on body '" & targetBody.Name & "'."
        Exit Function
    End If

    swCutFeat.Name = featName
    CreateScopedHoleCut = True
End Function

Private Function ExecuteBodyScopedCut( _
    ByVal swModel As SldWorks.ModelDoc2, _
    ByVal swFeatMgr As SldWorks.FeatureManager, _
    ByVal swSelMgr As SldWorks.SelectionMgr, _
    ByVal swSketchFeat As SldWorks.Feature, _
    ByVal targetBody As SldWorks.Body2, _
    ByVal depthM As Double, _
    ByVal flipDir As Boolean) As SldWorks.Feature

    swModel.ClearSelection2 True
    swSketchFeat.Select2 False, 0

    Dim swSelData As SldWorks.SelectData
    Set swSelData = swSelMgr.CreateSelectData
    swSelData.Mark = FEATURE_SCOPE_BODY_MARK
    targetBody.Select2 True, swSelData

    Set ExecuteBodyScopedCut = swFeatMgr.FeatureCut3( _
        True, False, flipDir, _
        SW_END_COND_BLIND, SW_END_COND_BLIND, _
        depthM, 0#, _
        False, False, False, False, 0#, 0#, _
        False, False, False, False, False, _
        True, False, _
        False, False, False, _
        SW_START_SKETCH_PLANE, 0#, False)
End Function

Private Function CreateRefPlaneFromFace( _
    ByVal swModel As SldWorks.ModelDoc2, _
    ByVal swFeatMgr As SldWorks.FeatureManager, _
    ByVal swFace As SldWorks.Face2) As SldWorks.Feature

    Set CreateRefPlaneFromFace = Nothing

    Dim verts() As SldWorks.Vertex
    Dim vCount As Long
    If Not GetOuterLoopVertices(swFace, verts, vCount) Then Exit Function
    If vCount < 3 Then Exit Function

    Dim p0 As Variant
    p0 = verts(0).GetPoint

    Dim idx1 As Long
    Dim idx2 As Long
    idx1 = -1: idx2 = -1

    Dim i As Long
    Dim j As Long
    For i = 1 To vCount - 2
        Dim p1 As Variant
        p1 = verts(i).GetPoint
        Dim v1(2) As Double
        v1(0) = p1(0) - p0(0): v1(1) = p1(1) - p0(1): v1(2) = p1(2) - p0(2)
        For j = i + 1 To vCount - 1
            Dim p2 As Variant
            p2 = verts(j).GetPoint
            Dim v2(2) As Double
            v2(0) = p2(0) - p0(0): v2(1) = p2(1) - p0(1): v2(2) = p2(2) - p0(2)
            Dim cr(2) As Double
            VecCross v1, v2, cr
            Dim area2 As Double
            area2 = Sqr(cr(0) * cr(0) + cr(1) * cr(1) + cr(2) * cr(2))
            If area2 > 0.000001 Then
                idx1 = i
                idx2 = j
                Exit For
            End If
        Next j
        If idx1 >= 0 Then Exit For
    Next i

    If idx1 < 0 Or idx2 < 0 Then Exit Function

    swModel.ClearSelection2 True
    Dim e0 As SldWorks.Entity
    Dim e1 As SldWorks.Entity
    Dim e2 As SldWorks.Entity
    Set e0 = verts(0)
    Set e1 = verts(idx1)
    Set e2 = verts(idx2)

    If Not e0.Select4(False, Nothing) Then Exit Function
    If Not e1.Select4(True, Nothing) Then Exit Function
    If Not e2.Select4(True, Nothing) Then Exit Function

    Set CreateRefPlaneFromFace = swFeatMgr.InsertRefPlane(4, 0#, 4, 0#, 4, 0#)
End Function

Private Function GetNextShelfIndex(ByVal swPart As SldWorks.PartDoc) As Long
    Dim idx As Long
    idx = 1
    Do While Not swPart.FeatureByName("SP_Side_D" & CStr(SIDE_PIN_DIA_MM) & "_S" & CStr(idx)) Is Nothing
        idx = idx + 1
    Loop
    GetNextShelfIndex = idx
End Function

' =============================================================================
' Face Plane & Boundary Helpers
' =============================================================================
Private Function GetFacePlane( _
    ByVal swFace As SldWorks.Face2, _
    ByRef outNormal() As Double, _
    ByRef outPoint() As Double) As Boolean

    GetFacePlane = False

    Dim swSurf As SldWorks.Surface
    Set swSurf = swFace.GetSurface
    If swSurf Is Nothing Then Exit Function

    If swSurf.IsPlane Then
        Dim vN As Variant
        vN = swFace.Normal
        outNormal(0) = vN(0): outNormal(1) = vN(1): outNormal(2) = vN(2)
        VecNormalize outNormal

        Dim pParams As Variant
        pParams = swSurf.PlaneParams
        outPoint(0) = pParams(3): outPoint(1) = pParams(4): outPoint(2) = pParams(5)
        GetFacePlane = True
        Exit Function
    End If

    If swSurf.IsCylinder Or swSurf.IsCone Or swSurf.IsSphere Or swSurf.IsTorus Then Exit Function

    Dim verts() As SldWorks.Vertex
    Dim vCount As Long
    If Not GetOuterLoopVertices(swFace, verts, vCount) Then Exit Function
    If vCount < 3 Then Exit Function

    Dim vPt0 As Variant
    vPt0 = verts(0).GetPoint
    outPoint(0) = vPt0(0): outPoint(1) = vPt0(1): outPoint(2) = vPt0(2)

    Dim vEval As Variant
    vEval = swSurf.EvaluateAtPoint(outPoint(0), outPoint(1), outPoint(2))
    If IsEmpty(vEval) Then Exit Function

    outNormal(0) = vEval(0): outNormal(1) = vEval(1): outNormal(2) = vEval(2)
    VecNormalize outNormal

    If swFace.FaceInSurfaceSense Then
        outNormal(0) = -outNormal(0)
        outNormal(1) = -outNormal(1)
        outNormal(2) = -outNormal(2)
    End If

    Dim i As Long
    For i = 1 To vCount - 1
        Dim vPt As Variant
        vPt = verts(i).GetPoint
        Dim d As Double
        d = Abs((vPt(0) - outPoint(0)) * outNormal(0) + _
                (vPt(1) - outPoint(1)) * outNormal(1) + _
                (vPt(2) - outPoint(2)) * outNormal(2))
        If d > 0.00005 Then Exit Function
    Next i

    GetFacePlane = True
End Function

Private Function GetOuterLoopVertices( _
    ByVal swFace As SldWorks.Face2, _
    ByRef outVerts() As SldWorks.Vertex, _
    ByRef outCount As Long) As Boolean

    GetOuterLoopVertices = False
    outCount = 0

    Dim swLoop As SldWorks.Loop2
    Set swLoop = swFace.GetFirstLoop

    Do While Not swLoop Is Nothing
        If swLoop.IsOuter Then
            Dim vVerts As Variant
            vVerts = swLoop.GetVertices
            If IsArray(vVerts) Then
                Dim lb As Long
                Dim ub As Long
                lb = LBound(vVerts)
                ub = UBound(vVerts)
                If ub >= lb Then
                    Dim n As Long
                    n = ub - lb + 1
                    ReDim outVerts(n - 1)
                    Dim i As Long
                    For i = lb To ub
                        Dim swV As SldWorks.Vertex
                        Set swV = vVerts(i)
                        If Not swV Is Nothing Then
                            Set outVerts(outCount) = swV
                            outCount = outCount + 1
                        End If
                    Next i
                    If outCount > 0 Then
                        ReDim Preserve outVerts(outCount - 1)
                        GetOuterLoopVertices = True
                        Exit Function
                    End If
                End If
            End If
        End If
        Set swLoop = swLoop.GetNext
    Loop
End Function

Private Function GetFaceSpanAlongAxis( _
    ByVal swFace As SldWorks.Face2, _
    ByRef origin() As Double, _
    ByRef axis() As Double, _
    ByRef outMin As Double, _
    ByRef outMax As Double) As Boolean

    GetFaceSpanAlongAxis = False
    Dim foundAny As Boolean
    foundAny = False

    Dim swLoop As SldWorks.Loop2
    Set swLoop = swFace.GetFirstLoop

    Do While Not swLoop Is Nothing
        If swLoop.IsOuter Then
            Dim vVerts As Variant
            vVerts = swLoop.GetVertices
            If IsArray(vVerts) Then
                Dim lb As Long
                Dim ub As Long
                lb = LBound(vVerts)
                ub = UBound(vVerts)
                If ub >= lb Then
                    Dim i As Long
                    For i = lb To ub
                        Dim swVert As SldWorks.Vertex
                        Set swVert = vVerts(i)
                        If Not swVert Is Nothing Then
                            Dim vPt As Variant
                            vPt = swVert.GetPoint
                            Dim rel(2) As Double
                            rel(0) = vPt(0) - origin(0)
                            rel(1) = vPt(1) - origin(1)
                            rel(2) = vPt(2) - origin(2)

                            Dim proj As Double
                            proj = VecDot(rel, axis)

                            If Not foundAny Then
                                outMin = proj
                                outMax = proj
                                foundAny = True
                            Else
                                If proj < outMin Then outMin = proj
                                If proj > outMax Then outMax = proj
                            End If
                        End If
                    Next i
                End If
            End If
        End If
        Set swLoop = swLoop.GetNext
    Loop

    GetFaceSpanAlongAxis = foundAny
End Function

' =============================================================================
' 3D Vector Math Helpers
' =============================================================================
Private Sub ComputePoint3D( _
    ByRef origin() As Double, _
    ByRef v1() As Double, ByVal s1 As Double, _
    ByRef v2() As Double, ByVal s2 As Double, _
    ByRef v3() As Double, ByVal s3 As Double, _
    ByRef outPts() As Double, ByVal rowIdx As Long)

    outPts(rowIdx, 0) = origin(0) + s1 * v1(0) + s2 * v2(0) + s3 * v3(0)
    outPts(rowIdx, 1) = origin(1) + s1 * v1(1) + s2 * v2(1) + s3 * v3(1)
    outPts(rowIdx, 2) = origin(2) + s1 * v1(2) + s2 * v2(2) + s3 * v3(2)
End Sub

Private Function VecDot(ByRef a() As Double, ByRef b() As Double) As Double
    VecDot = a(0) * b(0) + a(1) * b(1) + a(2) * b(2)
End Function

Private Sub VecCross(ByRef a() As Double, ByRef b() As Double, ByRef outV() As Double)
    outV(0) = a(1) * b(2) - a(2) * b(1)
    outV(1) = a(2) * b(0) - a(0) * b(2)
    outV(2) = a(0) * b(1) - a(1) * b(0)
End Sub

Private Sub VecNormalize(ByRef v() As Double)
    Dim mag As Double
    mag = Sqr(v(0) * v(0) + v(1) * v(1) + v(2) * v(2))
    If mag > 0.0000000001 Then
        v(0) = v(0) / mag
        v(1) = v(1) / mag
        v(2) = v(2) / mag
    End If
End Sub

Private Function MinDbl(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then MinDbl = a Else MinDbl = b
End Function

Private Function MaxDbl(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then MaxDbl = a Else MaxDbl = b
End Function
