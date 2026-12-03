Attribute VB_Name = "PanelDxfExportMacro"
Option Explicit

' =============================================================================
' SolidWorks Multi-Body Woodworking Macro: Layered 1:1 Panel DXF Exporter
' =============================================================================
' Purpose:
'   Exports ALL woodworking panel bodies (any thickness: 8 mm, 16 mm, 18 mm,
'   30 mm, etc. - auto-detected) from a Multi-Body Part (.SLDPRT) into a
'   SINGLE 1:1 scale, layered AutoCAD R12 DXF file.
'
'   Each panel is exported with TWO perpendicular (normal-to-face) views:
'     - FRONT View (left)  : Normal to the panel's primary face
'     - BACK  View (right) : Normal to the opposite face (flipped 180 deg L-R)
'
'   Both views include:
'     - Outer cutting profile (CUT_OUTER)
'     - Non-circular inner cutouts / slots (CUT_INNER)
'     - Visible surface holes grouped into dynamic diameter/depth CNC layers:
'         DRILL_D<dia>_Z<depth>  (blind holes, e.g. DRILL_D15_Z13.5)
'         DRILL_THRU_D<dia>      (through holes)
'     - Hidden opposite-face blind holes as dashed circles (HIDDEN_FACE_HOLES)
'     - Hidden edge (cumba) holes as dashed rectangles + centerlines on BOTH
'       Front and Back views (HIDDEN_EDGE_HOLES, EDGE_DRILL_CENTER)
'     - Panel name, view tag, and auto-detected L x W x T mm labels (TEXT_LABELS)
'
' Usage:
'   1. Open a Multi-Body Part (.SLDPRT).
'   2. Run PanelDxfExportMacro.main (no selection required).
'   3. The DXF file is saved next to the .SLDPRT file as <PartName>_Panels.dxf.
' =============================================================================

' ---- Unit Conversion --------------------------------------------------------
Private Const MM_TO_M As Double = 0.001
Private Const M_TO_MM As Double = 1000#
Private Const PI As Double = 3.14159265358979

' ---- Panel Filtering & Layout Settings (mm) ---------------------------------
Private Const MIN_PANEL_THICKNESS_MM As Double = 2#    ' Ignore bodies thinner than 2 mm
Private Const MIN_PANEL_AREA_M2 As Double = 0.001      ' Ignore tiny hardware solids (< 10 cm^2)
Private Const VIEW_GAP_MM As Double = 80#              ' Horizontal gap between FRONT and BACK views
Private Const ROW_GAP_MM As Double = 140#              ' Vertical gap between consecutive panels
Private Const LABEL_TEXT_HEIGHT_MM As Double = 14#     ' Header text height
Private Const HOLE_TEXT_HEIGHT_MM As Double = 5#       ' Optional hole callout text height
Private Const SHOW_HOLE_CALLOUTS As Boolean = True     ' Annotate edge/cam hole sizes on TEXT_LABELS
Private Const SPLINE_SEGMENTS As Long = 24             ' Tessellation segments for curved spline edges

' ---- Standard Layer Names ---------------------------------------------------
Private Const LYR_CUT_OUTER As String = "CUT_OUTER"
Private Const LYR_CUT_INNER As String = "CUT_INNER"
Private Const LYR_HIDDEN_FACE As String = "HIDDEN_FACE_HOLES"
Private Const LYR_HIDDEN_EDGE As String = "HIDDEN_EDGE_HOLES"
Private Const LYR_EDGE_CENTER As String = "EDGE_DRILL_CENTER"
Private Const LYR_TEXT As String = "TEXT_LABELS"

' ---- SolidWorks Constants ---------------------------------------------------
Private Const SW_DOC_PART As Long = 1
Private Const SW_SOLID_BODY As Long = 0

' ---- Data Types -------------------------------------------------------------
Private Type HoleRec
    HoleType As Long       ' 1 = Front blind, 2 = Back blind, 3 = Through, 4 = Edge (cumba)
    DiaMM As Double
    DepthMM As Double
    X1 As Double           ' Panel-local X start (mm)
    Y1 As Double           ' Panel-local Y start (mm)
    X2 As Double           ' Panel-local X end (mm) (for edge holes)
    Y2 As Double           ' Panel-local Y end (mm) (for edge holes)
    ZMin As Double         ' Panel-local Z min (mm)
    ZMax As Double         ' Panel-local Z max (mm)
    AxisX As Double        ' Panel-local axis X (for dedup)
    AxisY As Double        ' Panel-local axis Y
    AxisZ As Double        ' Panel-local axis Z
End Type

Private Type PanelRec
    Body As SldWorks.Body2
    BodyName As String
    FrontFace As SldWorks.Face2
    BackFace As SldWorks.Face2
    NFront(2) As Double
    UAxis(2) As Double
    VAxis(2) As Double
    Origin(2) As Double
    LengthMM As Double
    WidthMM As Double
    ThicknessMM As Double
End Type

' ---- Dynamic DXF Buffers ----------------------------------------------------
Private mEntities() As String
Private mEntityCount As Long
Private mEntityCap As Long

Private mLayerNames() As String
Private mLayerColors() As Long
Private mLayerLTypes() As String
Private mLayerCount As Long

' =============================================================================
' Entry Point
' =============================================================================
Public Sub main()
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swPart As SldWorks.PartDoc

    On Error GoTo ErrHandler

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        MsgBox "No active SolidWorks document found.", vbExclamation, "Panel DXF Exporter"
        Exit Sub
    End If

    If swModel.GetType <> SW_DOC_PART Then
        MsgBox "This macro requires an active Multi-Body Part (.SLDPRT) document.", vbExclamation, "Panel DXF Exporter"
        Exit Sub
    End If

    Set swPart = swModel

    Dim vBodies As Variant
    vBodies = swPart.GetBodies2(SW_SOLID_BODY, True)
    If Not IsArray(vBodies) Then
        MsgBox "No visible solid bodies found in this part.", vbExclamation, "Panel DXF Exporter"
        Exit Sub
    End If

    Dim lb As Long, ub As Long
    lb = LBound(vBodies): ub = UBound(vBodies)
    If ub < lb Then
        MsgBox "No visible solid bodies found in this part.", vbExclamation, "Panel DXF Exporter"
        Exit Sub
    End If

    ' Determine output DXF path
    Dim outPath As String
    outPath = BuildOutputDxfPath(swModel)

    ' Reset DXF buffers & register base layers
    InitDxfBuffers

    Dim panelCount As Long
    Dim skippedCount As Long
    Dim totalHoles As Long
    panelCount = 0
    skippedCount = 0
    totalHoles = 0

    Dim curY As Double
    curY = 0#

    Dim i As Long
    For i = lb To ub
        Dim swBody As SldWorks.Body2
        Set swBody = vBodies(i)
        If Not swBody Is Nothing Then
            Dim pnl As PanelRec
            If AnalyzePanelBody(swBody, pnl) Then
                panelCount = panelCount + 1

                ' Extract all cylindrical holes (front, back, through, edge)
                Dim holes() As HoleRec
                Dim holeCount As Long
                ExtractPanelHoles pnl, holes, holeCount
                totalHoles = totalHoles + holeCount

                ' Compute row origin (stack downward so P01 is at top)
                Dim rowBottomY As Double
                rowBottomY = curY - pnl.WidthMM

                Dim frontOffX As Double
                Dim backOffX As Double
                frontOffX = 0#
                backOffX = pnl.LengthMM + VIEW_GAP_MM

                ' Emit FRONT View (left)
                EmitPanelView pnl, False, frontOffX, rowBottomY, holes, holeCount, panelCount

                ' Emit BACK View (right, flipped 180 deg left-to-right)
                EmitPanelView pnl, True, backOffX, rowBottomY, holes, holeCount, panelCount

                curY = rowBottomY - ROW_GAP_MM
            Else
                skippedCount = skippedCount + 1
            End If
        End If
    Next i

    If panelCount = 0 Then
        MsgBox "No valid flat panel bodies were detected.", vbExclamation, "Panel DXF Exporter"
        Exit Sub
    End If

    WriteDxfFile outPath

    Dim msg As String
    msg = "DXF export completed successfully!" & vbCrLf & vbCrLf & _
          "  Exported Panels : " & CStr(panelCount) & " (" & CStr(panelCount * 2) & " views: FRONT + BACK)" & vbCrLf & _
          "  Detected Holes  : " & CStr(totalHoles) & vbCrLf & _
          "  Skipped Bodies  : " & CStr(skippedCount) & vbCrLf & _
          "  Scale / Units   : 1:1 (mm)" & vbCrLf & _
          "  Output File     : " & outPath

    MsgBox msg, vbInformation, "Panel DXF Exporter"
    Exit Sub

ErrHandler:
    Dim errNum As Long
    Dim errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    MsgBox "Unexpected error (" & CStr(errNum) & "): " & errDesc, vbCritical, "Panel DXF Exporter"
End Sub

Private Function BuildOutputDxfPath(ByVal swModel As SldWorks.ModelDoc2) As String
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    Dim fullPath As String
    fullPath = swModel.GetPathName

    If Len(fullPath) > 0 Then
        Dim parentDir As String
        parentDir = fso.GetParentFolderName(fullPath)
        If Len(parentDir) > 0 And fso.FolderExists(parentDir) Then
            Dim baseName As String
            baseName = fso.GetBaseName(fullPath)
            BuildOutputDxfPath = fso.BuildPath(parentDir, baseName & "_Panels.dxf")
            Exit Function
        End If
    End If

    Dim wsh As Object
    Set wsh = CreateObject("WScript.Shell")
    Dim deskDir As String
    deskDir = wsh.SpecialFolders("Desktop")
    If Len(deskDir) = 0 Or Not fso.FolderExists(deskDir) Then
        deskDir = Environ$("TEMP")
    End If

    Dim docTitle As String
    docTitle = swModel.GetTitle
    If Len(docTitle) = 0 Then docTitle = "SolidWorks"
    Dim dotPos As Long
    dotPos = InStrRev(docTitle, ".")
    If dotPos > 0 Then docTitle = Left$(docTitle, dotPos - 1)

    BuildOutputDxfPath = fso.BuildPath(deskDir, docTitle & "_Panels.dxf")
End Function

' =============================================================================
' Panel Geometry & Thickness Auto-Detection
' =============================================================================
Private Function AnalyzePanelBody(ByVal swBody As SldWorks.Body2, ByRef pnl As PanelRec) As Boolean
    AnalyzePanelBody = False

    ' Collect all planar faces with their normals, points, and areas
    Dim faces() As SldWorks.Face2
    Dim normals() As Double
    Dim points() As Double
    Dim areas() As Double
    Dim fCount As Long
    fCount = 0

    Dim cap As Long
    cap = 16
    ReDim faces(cap - 1)
    ReDim normals(cap - 1, 2)
    ReDim points(cap - 1, 2)
    ReDim areas(cap - 1)

    Dim swFace As SldWorks.Face2
    Set swFace = swBody.GetFirstFace
    Do While Not swFace Is Nothing
        Dim nF(2) As Double
        Dim pF(2) As Double
        If GetFacePlane(swFace, nF, pF) Then
            If fCount >= cap Then
                cap = cap * 2
                ReDim Preserve faces(cap - 1)
                ReDim Preserve areas(cap - 1)
                Resize2D normals, fCount, cap
                Resize2D points, fCount, cap
            End If
            Set faces(fCount) = swFace
            normals(fCount, 0) = nF(0): normals(fCount, 1) = nF(1): normals(fCount, 2) = nF(2)
            points(fCount, 0) = pF(0): points(fCount, 1) = pF(1): points(fCount, 2) = pF(2)
            areas(fCount) = swFace.GetArea
            fCount = fCount + 1
        End If
        Set swFace = swFace.GetNextFace
    Loop

    If fCount < 2 Then Exit Function

    ' Largest planar face -> FrontFace
    Dim frontIdx As Long
    frontIdx = 0
    Dim i As Long
    For i = 1 To fCount - 1
        If areas(i) > areas(frontIdx) Then frontIdx = i
    Next i

    If areas(frontIdx) < MIN_PANEL_AREA_M2 Then Exit Function

    Dim nFront(2) As Double
    Dim pFront(2) As Double
    nFront(0) = normals(frontIdx, 0): nFront(1) = normals(frontIdx, 1): nFront(2) = normals(frontIdx, 2)
    pFront(0) = points(frontIdx, 0): pFront(1) = points(frontIdx, 1): pFront(2) = points(frontIdx, 2)

    ' Largest opposing parallel planar face -> BackFace
    Dim backIdx As Long
    backIdx = -1
    Dim bestBackArea As Double
    bestBackArea = -1#
    For i = 0 To fCount - 1
        If i <> frontIdx Then
            Dim dotVal As Double
            dotVal = normals(i, 0) * nFront(0) + normals(i, 1) * nFront(1) + normals(i, 2) * nFront(2)
            If dotVal < -0.99 Then
                If areas(i) > bestBackArea Then
                    bestBackArea = areas(i)
                    backIdx = i
                End If
            End If
        End If
    Next i

    If backIdx < 0 Then Exit Function

    ' Auto-detect panel thickness (mm)
    Dim diff(2) As Double
    diff(0) = pFront(0) - points(backIdx, 0)
    diff(1) = pFront(1) - points(backIdx, 1)
    diff(2) = pFront(2) - points(backIdx, 2)

    Dim thickM As Double
    thickM = Abs(VecDot(diff, nFront))
    Dim thickMM As Double
    thickMM = thickM * M_TO_MM
    If thickMM < MIN_PANEL_THICKNESS_MM Then Exit Function

    ' Choose UAxis along the longest straight edge of FrontFace's outer loop
    Dim uAxis(2) As Double
    If Not GetLongestOuterEdgeDir(faces(frontIdx), nFront, uAxis) Then
        BuildFallbackPerpVector nFront, uAxis
    End If

    Dim vAxis(2) As Double
    VecCross nFront, uAxis, vAxis
    VecNormalize vAxis

    ' Measure FrontFace bounds along UAxis and VAxis
    Dim uMin As Double, uMax As Double
    Dim vMin As Double, vMax As Double
    If Not GetFaceSpanAlongAxis(faces(frontIdx), pFront, uAxis, uMin, uMax) Then Exit Function
    If Not GetFaceSpanAlongAxis(faces(frontIdx), pFront, vAxis, vMin, vMax) Then Exit Function

    Dim lenMM As Double, widMM As Double
    lenMM = (uMax - uMin) * M_TO_MM
    widMM = (vMax - vMin) * M_TO_MM
    If lenMM < 5# Or widMM < 5# Then Exit Function

    ' If Width > Length, swap so panel is always oriented horizontally (Length >= Width)
    If widMM > lenMM + 0.5 Then
        Dim tmpU(2) As Double
        tmpU(0) = vAxis(0): tmpU(1) = vAxis(1): tmpU(2) = vAxis(2)
        uAxis(0) = tmpU(0): uAxis(1) = tmpU(1): uAxis(2) = tmpU(2)
        VecCross nFront, uAxis, vAxis
        VecNormalize vAxis
        GetFaceSpanAlongAxis faces(frontIdx), pFront, uAxis, uMin, uMax
        GetFaceSpanAlongAxis faces(frontIdx), pFront, vAxis, vMin, vMax
        lenMM = (uMax - uMin) * M_TO_MM
        widMM = (vMax - vMin) * M_TO_MM
    End If

    ' Local origin on FrontFace at (uMin, vMin, 0)
    Dim origin(2) As Double
    origin(0) = pFront(0) + uMin * uAxis(0) + vMin * vAxis(0)
    origin(1) = pFront(1) + uMin * uAxis(1) + vMin * vAxis(1)
    origin(2) = pFront(2) + uMin * uAxis(2) + vMin * vAxis(2)

    Set pnl.Body = swBody
    pnl.BodyName = swBody.Name
    Set pnl.FrontFace = faces(frontIdx)
    Set pnl.BackFace = faces(backIdx)

    For i = 0 To 2
        pnl.NFront(i) = nFront(i)
        pnl.UAxis(i) = uAxis(i)
        pnl.VAxis(i) = vAxis(i)
        pnl.Origin(i) = origin(i)
    Next i

    pnl.LengthMM = lenMM
    pnl.WidthMM = widMM
    pnl.ThicknessMM = thickMM

    AnalyzePanelBody = True
End Function

Private Function GetLongestOuterEdgeDir( _
    ByVal swFace As SldWorks.Face2, _
    ByRef nFace() As Double, _
    ByRef outDir() As Double) As Boolean

    GetLongestOuterEdgeDir = False
    Dim bestLen As Double
    bestLen = 0#

    Dim swLoop As SldWorks.Loop2
    Set swLoop = swFace.GetFirstLoop
    Do While Not swLoop Is Nothing
        If swLoop.IsOuter Then
            Dim vEdges As Variant
            vEdges = swLoop.GetEdges
            If IsArray(vEdges) Then
                Dim lb As Long, ub As Long
                lb = LBound(vEdges): ub = UBound(vEdges)
                If ub >= lb Then
                    Dim i As Long
                    For i = lb To ub
                        Dim swEdge As SldWorks.Edge
                        Set swEdge = vEdges(i)
                        If Not swEdge Is Nothing Then
                            Dim swCurve As SldWorks.Curve
                            Set swCurve = swEdge.GetCurve
                            If Not swCurve Is Nothing Then
                                If swCurve.IsLine Then
                                    Dim v1 As SldWorks.Vertex
                                    Dim v2 As SldWorks.Vertex
                                    Set v1 = swEdge.GetStartVertex
                                    Set v2 = swEdge.GetEndVertex
                                    If Not v1 Is Nothing And Not v2 Is Nothing Then
                                        Dim p1 As Variant, p2 As Variant
                                        p1 = v1.GetPoint: p2 = v2.GetPoint
                                        Dim d(2) As Double
                                        d(0) = p2(0) - p1(0): d(1) = p2(1) - p1(1): d(2) = p2(2) - p1(2)
                                        ' Project onto face plane
                                        Dim dn As Double
                                        dn = VecDot(d, nFace)
                                        d(0) = d(0) - dn * nFace(0)
                                        d(1) = d(1) - dn * nFace(1)
                                        d(2) = d(2) - dn * nFace(2)
                                        Dim mag As Double
                                        mag = Sqr(d(0) * d(0) + d(1) * d(1) + d(2) * d(2))
                                        If mag > bestLen Then
                                            bestLen = mag
                                            outDir(0) = d(0) / mag
                                            outDir(1) = d(1) / mag
                                            outDir(2) = d(2) / mag
                                            GetLongestOuterEdgeDir = True
                                        End If
                                    End If
                                End If
                            End If
                        End If
                    Next i
                End If
            End If
        End If
        Set swLoop = swLoop.GetNext
    Loop
End Function

' =============================================================================
' Cylindrical Hole Detection (Front, Back, Through, Edge/Cumba)
' =============================================================================
Private Sub ExtractPanelHoles(ByRef pnl As PanelRec, ByRef holes() As HoleRec, ByRef holeCount As Long)
    holeCount = 0
    Dim cap As Long
    cap = 16
    ReDim holes(cap - 1)

    Dim swFace As SldWorks.Face2
    Set swFace = pnl.Body.GetFirstFace

    Do While Not swFace Is Nothing
        Dim swSurf As SldWorks.Surface
        Set swSurf = swFace.GetSurface
        If Not swSurf Is Nothing Then
            If swSurf.IsCylinder Then
                Dim rec As HoleRec
                If AnalyzeCylinderFace(swFace, swSurf, pnl, rec) Then
                    ' Merge split half-cylinders sharing the same axis & diameter
                    Dim merged As Boolean
                    merged = TryMergeDuplicateHole(holes, holeCount, rec)
                    If Not merged Then
                        If holeCount >= cap Then
                            cap = cap * 2
                            ReDim Preserve holes(cap - 1)
                        End If
                        holes(holeCount) = rec
                        holeCount = holeCount + 1
                    End If
                End If
            End If
        End If
        Set swFace = swFace.GetNextFace
    Loop

    If holeCount > 0 Then
        ReDim Preserve holes(holeCount - 1)
    End If
End Sub

Private Function AnalyzeCylinderFace( _
    ByVal swFace As SldWorks.Face2, _
    ByVal swSurf As SldWorks.Surface, _
    ByRef pnl As PanelRec, _
    ByRef outRec As HoleRec) As Boolean

    AnalyzeCylinderFace = False

    Dim cParams As Variant
    cParams = swSurf.CylinderParams
    If Not IsArray(cParams) Then Exit Function

    Dim cylOrg(2) As Double
    Dim cylAxis(2) As Double
    Dim cylRadM As Double
    cylOrg(0) = cParams(0): cylOrg(1) = cParams(1): cylOrg(2) = cParams(2)
    cylAxis(0) = cParams(3): cylAxis(1) = cParams(4): cylAxis(2) = cParams(5)
    cylRadM = cParams(6)
    VecNormalize cylAxis

    Dim diaMM As Double
    diaMM = cylRadM * 2000#
    If diaMM < 1# Or diaMM > 120# Then Exit Function

    ' Sample all edges of the cylindrical face to determine:
    '   1) A sample point on the cylinder (to verify concave/internal hole vs convex fillet)
    '   2) Axial extent [aMin, aMax] along cylAxis
    Dim vEdges As Variant
    vEdges = swFace.GetEdges
    If Not IsArray(vEdges) Then Exit Function
    Dim lb As Long, ub As Long
    lb = LBound(vEdges): ub = UBound(vEdges)
    If ub < lb Then Exit Function

    Dim foundPt As Boolean
    foundPt = False
    Dim samplePt(2) As Double
    Dim aMin As Double, aMax As Double

    Dim i As Long, s As Long
    For i = lb To ub
        Dim swEdge As SldWorks.Edge
        Set swEdge = vEdges(i)
        If Not swEdge Is Nothing Then
            Dim ep As Variant
            ep = swEdge.GetCurveParams2
            If IsArray(ep) Then
                Dim t0 As Double, t1 As Double
                t0 = ep(6): t1 = ep(7)
                For s = 0 To 8
                    Dim t As Double
                    t = t0 + (t1 - t0) * (CDbl(s) / 8#)
                    Dim pt As Variant
                    pt = swEdge.Evaluate(t)
                    If IsArray(pt) Then
                        Dim rel(2) As Double
                        rel(0) = pt(0) - cylOrg(0)
                        rel(1) = pt(1) - cylOrg(1)
                        rel(2) = pt(2) - cylOrg(2)
                        Dim proj As Double
                        proj = VecDot(rel, cylAxis)

                        If Not foundPt Then
                            samplePt(0) = pt(0): samplePt(1) = pt(1): samplePt(2) = pt(2)
                            aMin = proj
                            aMax = proj
                            foundPt = True
                        Else
                            If proj < aMin Then aMin = proj
                            If proj > aMax Then aMax = proj
                        End If
                    End If
                Next s
            End If
        End If
    Next i

    If Not foundPt Then Exit Function
    Dim depthMM As Double
    depthMM = (aMax - aMin) * M_TO_MM
    If depthMM < 0.5 Then Exit Function

    ' Verify this cylinder is an INTERNAL HOLE (concave), not an external fillet/boss
    Dim vEval As Variant
    vEval = swSurf.EvaluateAtPoint(samplePt(0), samplePt(1), samplePt(2))
    If Not IsArray(vEval) Then Exit Function

    Dim outN(2) As Double
    outN(0) = vEval(0): outN(1) = vEval(1): outN(2) = vEval(2)
    If swFace.FaceInSurfaceSense Then
        outN(0) = -outN(0): outN(1) = -outN(1): outN(2) = -outN(2)
    End If

    Dim sRel(2) As Double
    sRel(0) = samplePt(0) - cylOrg(0)
    sRel(1) = samplePt(1) - cylOrg(1)
    sRel(2) = samplePt(2) - cylOrg(2)
    Dim sProj As Double
    sProj = VecDot(sRel, cylAxis)
    Dim radVec(2) As Double
    radVec(0) = sRel(0) - sProj * cylAxis(0)
    radVec(1) = sRel(1) - sProj * cylAxis(1)
    radVec(2) = sRel(2) - sProj * cylAxis(2)

    ' Internal hole normal points INWARD toward cylinder axis -> Dot(outN, radVec) < 0
    If VecDot(outN, radVec) >= 0# Then Exit Function

    ' Endpoints of the cylinder axis in 3D
    Dim pA(2) As Double, pB(2) As Double
    pA(0) = cylOrg(0) + aMin * cylAxis(0)
    pA(1) = cylOrg(1) + aMin * cylAxis(1)
    pA(2) = cylOrg(2) + aMin * cylAxis(2)
    pB(0) = cylOrg(0) + aMax * cylAxis(0)
    pB(1) = cylOrg(1) + aMax * cylAxis(1)
    pB(2) = cylOrg(2) + aMax * cylAxis(2)

    ' Map endpoints into panel-local coordinates (mm)
    Dim lx1 As Double, ly1 As Double, lz1 As Double
    Dim lx2 As Double, ly2 As Double, lz2 As Double
    WorldToPanelLocal pnl, pA, lx1, ly1, lz1
    WorldToPanelLocal pnl, pB, lx2, ly2, lz2

    Dim dotFace As Double
    dotFace = Abs(VecDot(cylAxis, pnl.NFront))

    outRec.DiaMM = diaMM
    outRec.DepthMM = depthMM
    outRec.X1 = lx1: outRec.Y1 = ly1
    outRec.X2 = lx2: outRec.Y2 = ly2
    outRec.ZMin = MinDbl(lz1, lz2)
    outRec.ZMax = MaxDbl(lz1, lz2)
    outRec.AxisX = VecDot(cylAxis, pnl.UAxis)
    outRec.AxisY = VecDot(cylAxis, pnl.VAxis)
    outRec.AxisZ = VecDot(cylAxis, pnl.NFront)

    ' Classify hole type
    If dotFace > 0.98 Then
        ' Face hole (perpendicular to Front/Back faces)
        Dim touchesFront As Boolean
        Dim touchesBack As Boolean
        touchesFront = (outRec.ZMax >= -0.6)
        touchesBack = (outRec.ZMin <= (-pnl.ThicknessMM + 0.6))

        If touchesFront And touchesBack Then
            outRec.HoleType = 3 ' Through hole
        ElseIf touchesFront Then
            outRec.HoleType = 1 ' Front blind hole
        ElseIf touchesBack Then
            outRec.HoleType = 2 ' Back blind hole
        Else
            Exit Function ' Internal cavity not reaching either face
        End If
        AnalyzeCylinderFace = True
    ElseIf dotFace < 0.05 Then
        ' Edge (cumba) hole parallel to Front/Back faces
        outRec.HoleType = 4
        AnalyzeCylinderFace = True
    End If
End Function

Private Function TryMergeDuplicateHole(ByRef holes() As HoleRec, ByVal count As Long, ByRef rec As HoleRec) As Boolean
    TryMergeDuplicateHole = False
    Dim i As Long
    For i = 0 To count - 1
        If holes(i).HoleType = rec.HoleType And Abs(holes(i).DiaMM - rec.DiaMM) < 0.15 Then
            If rec.HoleType <= 3 Then
                ' Face hole: same (X1, Y1)
                If Abs(holes(i).X1 - rec.X1) < 0.2 And Abs(holes(i).Y1 - rec.Y1) < 0.2 Then
                    holes(i).ZMin = MinDbl(holes(i).ZMin, rec.ZMin)
                    holes(i).ZMax = MaxDbl(holes(i).ZMax, rec.ZMax)
                    holes(i).DepthMM = holes(i).ZMax - holes(i).ZMin
                    TryMergeDuplicateHole = True
                    Exit Function
                End If
            Else
                ' Edge hole: check midpoint proximity & collinearity
                Dim mx1 As Double, my1 As Double
                Dim mx2 As Double, my2 As Double
                mx1 = (holes(i).X1 + holes(i).X2) * 0.5
                my1 = (holes(i).Y1 + holes(i).Y2) * 0.5
                mx2 = (rec.X1 + rec.X2) * 0.5
                my2 = (rec.Y1 + rec.Y2) * 0.5
                If Sqr((mx1 - mx2) ^ 2 + (my1 - my2) ^ 2) < 1# Then
                    ' Keep the longer span
                    If rec.DepthMM > holes(i).DepthMM Then
                        holes(i).X1 = rec.X1: holes(i).Y1 = rec.Y1
                        holes(i).X2 = rec.X2: holes(i).Y2 = rec.Y2
                        holes(i).DepthMM = rec.DepthMM
                    End If
                    TryMergeDuplicateHole = True
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

' =============================================================================
' DXF View Emission (FRONT & BACK Views)
' =============================================================================
Private Sub EmitPanelView( _
    ByRef pnl As PanelRec, _
    ByVal isBackView As Boolean, _
    ByVal offX As Double, _
    ByVal offY As Double, _
    ByRef holes() As HoleRec, _
    ByVal holeCount As Long, _
    ByVal panelNum As Long)

    ' 1. Emit face contour (CUT_OUTER and non-circular CUT_INNER)
    Dim viewFace As SldWorks.Face2
    If isBackView Then
        Set viewFace = pnl.BackFace
    Else
        Set viewFace = pnl.FrontFace
    End If

    EmitFaceContours pnl, viewFace, isBackView, offX, offY

    ' 2. Emit all holes (visible, hidden opposite-face, and hidden edge/cumba)
    Dim i As Long
    For i = 0 To holeCount - 1
        Dim h As HoleRec
        h = holes(i)

        If h.HoleType <= 3 Then
            ' Face hole (Front, Back, or Through)
            Dim cx As Double, cy As Double
            MapToView2D pnl, h.X1, h.Y1, isBackView, offX, offY, cx, cy

            Dim isVisible As Boolean
            Dim lyr As String

            If h.HoleType = 3 Then
                isVisible = True
                lyr = "DRILL_THRU_D" & FmtClean(h.DiaMM)
                EnsureLayer lyr, 4, "CONTINUOUS"
            ElseIf (h.HoleType = 1 And Not isBackView) Or (h.HoleType = 2 And isBackView) Then
                isVisible = True
                lyr = "DRILL_D" & FmtClean(h.DiaMM) & "_Z" & FmtClean(h.DepthMM)
                EnsureLayer lyr, 3, "CONTINUOUS"
            Else
                isVisible = False
                lyr = LYR_HIDDEN_FACE
            End If

            AddDxfCircle lyr, cx, cy, h.DiaMM * 0.5

            If SHOW_HOLE_CALLOUTS And isVisible And h.DiaMM >= 10# Then
                AddDxfText LYR_TEXT, cx + h.DiaMM * 0.5 + 2#, cy - HOLE_TEXT_HEIGHT_MM * 0.4, _
                           HOLE_TEXT_HEIGHT_MM, "D" & FmtClean(h.DiaMM) & "x" & FmtClean(h.DepthMM)
            End If
        Else
            ' Edge (cumba) hole -> dashed rectangle + centerline on BOTH Front and Back views
            Dim x1 As Double, y1 As Double, x2 As Double, y2 As Double
            MapToView2D pnl, h.X1, h.Y1, isBackView, offX, offY, x1, y1
            MapToView2D pnl, h.X2, h.Y2, isBackView, offX, offY, x2, y2

            Dim dx As Double, dy As Double, L As Double
            dx = x2 - x1: dy = y2 - y1
            L = Sqr(dx * dx + dy * dy)
            If L > 0.5 Then
                Dim ux As Double, uy As Double
                ux = dx / L: uy = dy / L
                Dim px As Double, py As Double
                px = -uy * (h.DiaMM * 0.5)
                py = ux * (h.DiaMM * 0.5)

                ' Dashed outline of hidden edge hole
                AddDxfLine LYR_HIDDEN_EDGE, x1 + px, y1 + py, x2 + px, y2 + py
                AddDxfLine LYR_HIDDEN_EDGE, x2 + px, y2 + py, x2 - px, y2 - py
                AddDxfLine LYR_HIDDEN_EDGE, x2 - px, y2 - py, x1 - px, y1 - py
                AddDxfLine LYR_HIDDEN_EDGE, x1 - px, y1 - py, x1 + px, y1 + py

                ' Centerline extended 2 mm on each end
                AddDxfLine LYR_EDGE_CENTER, x1 - 2# * ux, y1 - 2# * uy, x2 + 2# * ux, y2 + 2# * uy
            End If
        End If
    Next i

    ' 3. Emit header label above the view
    Dim viewTag As String
    If isBackView Then viewTag = "BACK" Else viewTag = "FRONT"

    Dim lbl As String
    lbl = "P" & Format$(panelNum, "00") & " | " & SanitizeAscii(pnl.BodyName) & " | " & viewTag & _
          " | " & FmtClean(pnl.LengthMM) & " x " & FmtClean(pnl.WidthMM) & " x " & FmtClean(pnl.ThicknessMM) & " mm"

    AddDxfText LYR_TEXT, offX, offY + pnl.WidthMM + 12#, LABEL_TEXT_HEIGHT_MM, lbl
End Sub

Private Sub EmitFaceContours( _
    ByRef pnl As PanelRec, _
    ByVal swFace As SldWorks.Face2, _
    ByVal isBackView As Boolean, _
    ByVal offX As Double, _
    ByVal offY As Double)

    Dim swLoop As SldWorks.Loop2
    Set swLoop = swFace.GetFirstLoop

    Do While Not swLoop Is Nothing
        Dim isOuter As Boolean
        isOuter = swLoop.IsOuter

        Dim vEdges As Variant
        vEdges = swLoop.GetEdges
        If IsArray(vEdges) Then
            Dim lb As Long, ub As Long
            lb = LBound(vEdges): ub = UBound(vEdges)
            If ub >= lb Then
                Dim edgeCount As Long
                edgeCount = ub - lb + 1

                ' Skip single-edge circular inner loops (already exported on DRILL_* layers with depth)
                Dim skipLoop As Boolean
                skipLoop = False
                If Not isOuter And edgeCount = 1 Then
                    Dim e0 As SldWorks.Edge
                    Set e0 = vEdges(lb)
                    If Not e0 Is Nothing Then
                        If e0.GetCurve.IsCircle Then skipLoop = True
                    End If
                End If

                If Not skipLoop Then
                    Dim lyr As String
                    If isOuter Then lyr = LYR_CUT_OUTER Else lyr = LYR_CUT_INNER

                    Dim i As Long
                    For i = lb To ub
                        Dim swEdge As SldWorks.Edge
                        Set swEdge = vEdges(i)
                        If Not swEdge Is Nothing Then
                            EmitEdgeEntity pnl, swEdge, isBackView, offX, offY, lyr
                        End If
                    Next i
                End If
            End If
        End If

        Set swLoop = swLoop.GetNext
    Loop
End Sub

Private Sub EmitEdgeEntity( _
    ByRef pnl As PanelRec, _
    ByVal swEdge As SldWorks.Edge, _
    ByVal isBackView As Boolean, _
    ByVal offX As Double, _
    ByVal offY As Double, _
    ByVal lyr As String)

    Dim swCurve As SldWorks.Curve
    Set swCurve = swEdge.GetCurve
    If swCurve Is Nothing Then Exit Sub

    Dim ep As Variant
    ep = swEdge.GetCurveParams2
    If Not IsArray(ep) Then Exit Sub
    Dim t0 As Double, t1 As Double
    t0 = ep(6): t1 = ep(7)

    If swCurve.IsLine Then
        Dim p1 As Variant, p2 As Variant
        p1 = swEdge.Evaluate(t0)
        p2 = swEdge.Evaluate(t1)
        If IsArray(p1) And IsArray(p2) Then
            Dim x1 As Double, y1 As Double, x2 As Double, y2 As Double
            WorldToView2D pnl, p1, isBackView, offX, offY, x1, y1
            WorldToView2D pnl, p2, isBackView, offX, offY, x2, y2
            AddDxfLine lyr, x1, y1, x2, y2
        End If
    ElseIf swCurve.IsCircle Then
        Dim cp As Variant
        cp = swCurve.CircleParams
        If IsArray(cp) Then
            Dim c3(2) As Double
            c3(0) = cp(0): c3(1) = cp(1): c3(2) = cp(2)
            Dim radMM As Double
            radMM = cp(6) * M_TO_MM
            Dim cx As Double, cy As Double
            WorldToView2D pnl, c3, isBackView, offX, offY, cx, cy

            Dim vS As SldWorks.Vertex, vE As SldWorks.Vertex
            Set vS = swEdge.GetStartVertex
            Set vE = swEdge.GetEndVertex

            If vS Is Nothing Or vE Is Nothing Then
                AddDxfCircle lyr, cx, cy, radMM
            Else
                Dim ps As Variant, pm As Variant, pe As Variant
                ps = swEdge.Evaluate(t0)
                pm = swEdge.Evaluate((t0 + t1) * 0.5)
                pe = swEdge.Evaluate(t1)
                If IsArray(ps) And IsArray(pm) And IsArray(pe) Then
                    Dim sx As Double, sy As Double, mx As Double, my As Double, ex As Double, ey As Double
                    WorldToView2D pnl, ps, isBackView, offX, offY, sx, sy
                    WorldToView2D pnl, pm, isBackView, offX, offY, mx, my
                    WorldToView2D pnl, pe, isBackView, offX, offY, ex, ey

                    If Sqr((sx - ex) ^ 2 + (sy - ey) ^ 2) < 0.01 Then
                        AddDxfCircle lyr, cx, cy, radMM
                    Else
                        Dim angS As Double, angM As Double, angE As Double
                        angS = Atan2Deg(sy - cy, sx - cx)
                        angM = Atan2Deg(my - cy, mx - cx)
                        angE = Atan2Deg(ey - cy, ex - cx)

                        ' DXF ARC is always CCW from startAngle to endAngle
                        If IsAngleBetweenCCW(angM, angS, angE) Then
                            AddDxfArc lyr, cx, cy, radMM, angS, angE
                        Else
                            AddDxfArc lyr, cx, cy, radMM, angE, angS
                        End If
                    End If
                End If
            End If
        End If
    Else
        ' Spline / ellipse -> tessellate into smooth line segments
        Dim k As Long
        Dim prevX As Double, prevY As Double
        For k = 0 To SPLINE_SEGMENTS
            Dim tk As Double
            tk = t0 + (t1 - t0) * (CDbl(k) / CDbl(SPLINE_SEGMENTS))
            Dim pk As Variant
            pk = swEdge.Evaluate(tk)
            If IsArray(pk) Then
                Dim kx As Double, ky As Double
                WorldToView2D pnl, pk, isBackView, offX, offY, kx, ky
                If k > 0 Then
                    AddDxfLine lyr, prevX, prevY, kx, ky
                End If
                prevX = kx: prevY = ky
            End If
        Next k
    End If
End Sub

' =============================================================================
' Coordinate Transforms
' =============================================================================
Private Sub WorldToPanelLocal( _
    ByRef pnl As PanelRec, _
    ByVal pt3D As Variant, _
    ByRef outX As Double, _
    ByRef outY As Double, _
    ByRef outZ As Double)

    Dim dx As Double, dy As Double, dz As Double
    dx = pt3D(0) - pnl.Origin(0)
    dy = pt3D(1) - pnl.Origin(1)
    dz = pt3D(2) - pnl.Origin(2)

    outX = (dx * pnl.UAxis(0) + dy * pnl.UAxis(1) + dz * pnl.UAxis(2)) * M_TO_MM
    outY = (dx * pnl.VAxis(0) + dy * pnl.VAxis(1) + dz * pnl.VAxis(2)) * M_TO_MM
    outZ = (dx * pnl.NFront(0) + dy * pnl.NFront(1) + dz * pnl.NFront(2)) * M_TO_MM
End Sub

Private Sub MapToView2D( _
    ByRef pnl As PanelRec, _
    ByVal lx As Double, _
    ByVal ly As Double, _
    ByVal isBackView As Boolean, _
    ByVal offX As Double, _
    ByVal offY As Double, _
    ByRef outX As Double, _
    ByRef outY As Double)

    If isBackView Then
        outX = offX + (pnl.LengthMM - lx)
    Else
        outX = offX + lx
    End If
    outY = offY + ly
End Sub

Private Sub WorldToView2D( _
    ByRef pnl As PanelRec, _
    ByVal pt3D As Variant, _
    ByVal isBackView As Boolean, _
    ByVal offX As Double, _
    ByVal offY As Double, _
    ByRef outX As Double, _
    ByRef outY As Double)

    Dim lx As Double, ly As Double, lz As Double
    WorldToPanelLocal pnl, pt3D, lx, ly, lz
    MapToView2D pnl, lx, ly, isBackView, offX, offY, outX, outY
End Sub

' =============================================================================
' DXF Buffer & Writer (AutoCAD R12 / AC1009, 1:1 mm, Layered)
' =============================================================================
Private Sub InitDxfBuffers()
    mEntityCap = 512
    mEntityCount = 0
    ReDim mEntities(mEntityCap - 1)

    mLayerCount = 0
    ReDim mLayerNames(31)
    ReDim mLayerColors(31)
    ReDim mLayerLTypes(31)

    EnsureLayer LYR_CUT_OUTER, 7, "CONTINUOUS"
    EnsureLayer LYR_CUT_INNER, 5, "CONTINUOUS"
    EnsureLayer LYR_HIDDEN_FACE, 8, "DASHED"
    EnsureLayer LYR_HIDDEN_EDGE, 1, "DASHED"
    EnsureLayer LYR_EDGE_CENTER, 6, "CENTER"
    EnsureLayer LYR_TEXT, 2, "CONTINUOUS"
End Sub

Private Sub EnsureLayer(ByVal lyrName As String, ByVal aciColor As Long, ByVal lineType As String)
    Dim i As Long
    For i = 0 To mLayerCount - 1
        If mLayerNames(i) = lyrName Then Exit Sub
    Next i

    If mLayerCount > UBound(mLayerNames) Then
        Dim newSz As Long
        newSz = (UBound(mLayerNames) + 1) * 2 - 1
        ReDim Preserve mLayerNames(newSz)
        ReDim Preserve mLayerColors(newSz)
        ReDim Preserve mLayerLTypes(newSz)
    End If

    mLayerNames(mLayerCount) = lyrName
    mLayerColors(mLayerCount) = aciColor
    mLayerLTypes(mLayerCount) = lineType
    mLayerCount = mLayerCount + 1
End Sub

Private Sub PushEntity(ByVal s As String)
    If mEntityCount >= mEntityCap Then
        mEntityCap = mEntityCap * 2
        ReDim Preserve mEntities(mEntityCap - 1)
    End If
    mEntities(mEntityCount) = s
    mEntityCount = mEntityCount + 1
End Sub

Private Sub AddDxfLine(ByVal lyr As String, ByVal x1 As Double, ByVal y1 As Double, ByVal x2 As Double, ByVal y2 As Double)
    Dim s As String
    s = "0" & vbCrLf & "LINE" & vbCrLf & _
        "8" & vbCrLf & lyr & vbCrLf & _
        "10" & vbCrLf & FmtNum(x1) & vbCrLf & _
        "20" & vbCrLf & FmtNum(y1) & vbCrLf & _
        "30" & vbCrLf & "0.0" & vbCrLf & _
        "11" & vbCrLf & FmtNum(x2) & vbCrLf & _
        "21" & vbCrLf & FmtNum(y2) & vbCrLf & _
        "31" & vbCrLf & "0.0"
    PushEntity s
End Sub

Private Sub AddDxfCircle(ByVal lyr As String, ByVal cx As Double, ByVal cy As Double, ByVal r As Double)
    Dim s As String
    s = "0" & vbCrLf & "CIRCLE" & vbCrLf & _
        "8" & vbCrLf & lyr & vbCrLf & _
        "10" & vbCrLf & FmtNum(cx) & vbCrLf & _
        "20" & vbCrLf & FmtNum(cy) & vbCrLf & _
        "30" & vbCrLf & "0.0" & vbCrLf & _
        "40" & vbCrLf & FmtNum(r)
    PushEntity s
End Sub

Private Sub AddDxfArc(ByVal lyr As String, ByVal cx As Double, ByVal cy As Double, ByVal r As Double, ByVal aStart As Double, ByVal aEnd As Double)
    Dim s As String
    s = "0" & vbCrLf & "ARC" & vbCrLf & _
        "8" & vbCrLf & lyr & vbCrLf & _
        "10" & vbCrLf & FmtNum(cx) & vbCrLf & _
        "20" & vbCrLf & FmtNum(cy) & vbCrLf & _
        "30" & vbCrLf & "0.0" & vbCrLf & _
        "40" & vbCrLf & FmtNum(r) & vbCrLf & _
        "50" & vbCrLf & FmtNum(aStart) & vbCrLf & _
        "51" & vbCrLf & FmtNum(aEnd)
    PushEntity s
End Sub

Private Sub AddDxfText(ByVal lyr As String, ByVal x As Double, ByVal y As Double, ByVal h As Double, ByVal txt As String)
    Dim s As String
    s = "0" & vbCrLf & "TEXT" & vbCrLf & _
        "8" & vbCrLf & lyr & vbCrLf & _
        "10" & vbCrLf & FmtNum(x) & vbCrLf & _
        "20" & vbCrLf & FmtNum(y) & vbCrLf & _
        "30" & vbCrLf & "0.0" & vbCrLf & _
        "40" & vbCrLf & FmtNum(h) & vbCrLf & _
        "1" & vbCrLf & SanitizeAscii(txt)
    PushEntity s
End Sub

Private Sub WriteDxfFile(ByVal filePath As String)
    Dim fso As Object
    Dim ts As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set ts = fso.CreateTextFile(filePath, True, False)

    ' HEADER
    ts.WriteLine "0": ts.WriteLine "SECTION"
    ts.WriteLine "2": ts.WriteLine "HEADER"
    ts.WriteLine "9": ts.WriteLine "$ACADVER"
    ts.WriteLine "1": ts.WriteLine "AC1009"
    ts.WriteLine "9": ts.WriteLine "$INSUNITS"
    ts.WriteLine "70": ts.WriteLine "4"
    ts.WriteLine "9": ts.WriteLine "$MEASUREMENT"
    ts.WriteLine "70": ts.WriteLine "1"
    ts.WriteLine "9": ts.WriteLine "$LTSCALE"
    ts.WriteLine "40": ts.WriteLine "1.0"
    ts.WriteLine "0": ts.WriteLine "ENDSEC"

    ' TABLES
    ts.WriteLine "0": ts.WriteLine "SECTION"
    ts.WriteLine "2": ts.WriteLine "TABLES"

    ' LTYPE table
    ts.WriteLine "0": ts.WriteLine "TABLE"
    ts.WriteLine "2": ts.WriteLine "LTYPE"
    ts.WriteLine "70": ts.WriteLine "3"

    ' CONTINUOUS
    ts.WriteLine "0": ts.WriteLine "LTYPE"
    ts.WriteLine "2": ts.WriteLine "CONTINUOUS"
    ts.WriteLine "70": ts.WriteLine "0"
    ts.WriteLine "3": ts.WriteLine "Solid line"
    ts.WriteLine "72": ts.WriteLine "65"
    ts.WriteLine "73": ts.WriteLine "0"
    ts.WriteLine "40": ts.WriteLine "0.0"

    ' DASHED
    ts.WriteLine "0": ts.WriteLine "LTYPE"
    ts.WriteLine "2": ts.WriteLine "DASHED"
    ts.WriteLine "70": ts.WriteLine "0"
    ts.WriteLine "3": ts.WriteLine "Dashed __ __ __"
    ts.WriteLine "72": ts.WriteLine "65"
    ts.WriteLine "73": ts.WriteLine "2"
    ts.WriteLine "40": ts.WriteLine "7.5"
    ts.WriteLine "49": ts.WriteLine "5.0"
    ts.WriteLine "49": ts.WriteLine "-2.5"

    ' CENTER
    ts.WriteLine "0": ts.WriteLine "LTYPE"
    ts.WriteLine "2": ts.WriteLine "CENTER"
    ts.WriteLine "70": ts.WriteLine "0"
    ts.WriteLine "3": ts.WriteLine "Center ____ _ ____"
    ts.WriteLine "72": ts.WriteLine "65"
    ts.WriteLine "73": ts.WriteLine "4"
    ts.WriteLine "40": ts.WriteLine "13.5"
    ts.WriteLine "49": ts.WriteLine "8.0"
    ts.WriteLine "49": ts.WriteLine "-2.0"
    ts.WriteLine "49": ts.WriteLine "1.5"
    ts.WriteLine "49": ts.WriteLine "-2.0"
    ts.WriteLine "0": ts.WriteLine "ENDTAB"

    ' LAYER table
    ts.WriteLine "0": ts.WriteLine "TABLE"
    ts.WriteLine "2": ts.WriteLine "LAYER"
    ts.WriteLine "70": ts.WriteLine CStr(mLayerCount)

    Dim i As Long
    For i = 0 To mLayerCount - 1
        ts.WriteLine "0": ts.WriteLine "LAYER"
        ts.WriteLine "2": ts.WriteLine mLayerNames(i)
        ts.WriteLine "70": ts.WriteLine "0"
        ts.WriteLine "62": ts.WriteLine CStr(mLayerColors(i))
        ts.WriteLine "6": ts.WriteLine mLayerLTypes(i)
    Next i
    ts.WriteLine "0": ts.WriteLine "ENDTAB"
    ts.WriteLine "0": ts.WriteLine "ENDSEC"

    ' ENTITIES
    ts.WriteLine "0": ts.WriteLine "SECTION"
    ts.WriteLine "2": ts.WriteLine "ENTITIES"
    For i = 0 To mEntityCount - 1
        ts.WriteLine mEntities(i)
    Next i
    ts.WriteLine "0": ts.WriteLine "ENDSEC"
    ts.WriteLine "0": ts.WriteLine "EOF"

    ts.Close
End Sub

' =============================================================================
' Face Plane & Boundary Helpers (Analytic + Flat B-Spline Safe)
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
                Dim lb As Long, ub As Long
                lb = LBound(vVerts): ub = UBound(vVerts)
                If ub >= lb Then
                    ReDim outVerts(ub - lb)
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
                Dim lb As Long, ub As Long
                lb = LBound(vVerts): ub = UBound(vVerts)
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
                                outMin = proj: outMax = proj: foundAny = True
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
' Math, Formatting & Utility Helpers
' =============================================================================
Private Sub Resize2D(ByRef arr() As Double, ByVal curRows As Long, ByVal newRows As Long)
    Dim tmp() As Double
    ReDim tmp(newRows - 1, 2)
    Dim r As Long
    For r = 0 To curRows - 1
        tmp(r, 0) = arr(r, 0)
        tmp(r, 1) = arr(r, 1)
        tmp(r, 2) = arr(r, 2)
    Next r
    arr = tmp
End Sub

Private Sub BuildFallbackPerpVector(ByRef n() As Double, ByRef outU() As Double)
    Dim refV(2) As Double
    If Abs(n(0)) < 0.9 Then
        refV(0) = 1#: refV(1) = 0#: refV(2) = 0#
    Else
        refV(0) = 0#: refV(1) = 1#: refV(2) = 0#
    End If
    VecCross n, refV, outU
    VecNormalize outU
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

Private Function Atan2Deg(ByVal y As Double, ByVal x As Double) As Double
    Dim ang As Double
    If Abs(x) < 0.000000001 Then
        If y >= 0# Then ang = 90# Else ang = 270#
    Else
        ang = Atn(y / x) * (180# / PI)
        If x < 0# Then ang = ang + 180#
    End If
    Do While ang < 0#: ang = ang + 360#: Loop
    Do While ang >= 360#: ang = ang - 360#: Loop
    Atan2Deg = ang
End Function

Private Function IsAngleBetweenCCW(ByVal aMid As Double, ByVal aStart As Double, ByVal aEnd As Double) As Boolean
    Dim spanTotal As Double
    Dim spanMid As Double
    spanTotal = aEnd - aStart
    If spanTotal < 0# Then spanTotal = spanTotal + 360#
    spanMid = aMid - aStart
    If spanMid < 0# Then spanMid = spanMid + 360#
    IsAngleBetweenCCW = (spanMid <= spanTotal + 0.01)
End Function

' Locale-safe decimal formatter (always uses '.' even on Turkish/European Windows)
Private Function FmtNum(ByVal v As Double) As String
    If Abs(v) < 0.00005 Then v = 0#
    FmtNum = Replace(Format$(v, "0.0000"), ",", ".")
End Function

' Clean rounded formatter for layer names and labels (e.g. 15.0 -> "15", 13.5 -> "13.5")
Private Function FmtClean(ByVal v As Double) As String
    Dim r As Double
    r = Int(v * 10# + 0.5) / 10#
    Dim s As String
    s = Replace(Format$(r, "0.0"), ",", ".")
    If Right$(s, 2) = ".0" Then s = Left$(s, Len(s) - 2)
    FmtClean = s
End Function

' Converts non-ASCII characters (e.g. Turkish) to clean ASCII for universal R12 DXF compatibility
Private Function SanitizeAscii(ByVal txt As String) As String
    Dim s As String
    s = txt
    s = Replace(s, ChrW(304), "I") ' I-dot
    s = Replace(s, ChrW(305), "i") ' dotless-i
    s = Replace(s, ChrW(350), "S"): s = Replace(s, ChrW(351), "s")
    s = Replace(s, ChrW(286), "G"): s = Replace(s, ChrW(287), "g")
    s = Replace(s, ChrW(220), "U"): s = Replace(s, ChrW(252), "u")
    s = Replace(s, ChrW(214), "O"): s = Replace(s, ChrW(246), "o")
    s = Replace(s, ChrW(199), "C"): s = Replace(s, ChrW(231), "c")
    SanitizeAscii = s
End Function
