Attribute VB_Name = "MinifixDowelMacro"
Option Explicit

' =============================================================================
' SolidWorks Multi-Body Woodworking Macro: Minifix + Dowel Hole Generator
' =============================================================================
' Purpose:
'   Automatically drills Minifix (cam, bolt shaft, M6 sleeve) and wooden dowel
'   holes across a perpendicular panel joint inside a Multi-Body Part (.SLDPRT).
'
' Default Hardware Specification (18 mm board):
'   - Minifix Cam Pocket   : Dia 15.0 mm x Depth 13.5 mm, Setback B = 34.0 mm
'   - Minifix Bolt Shaft   : Dia  6.0 mm x Depth 34.0 mm (edge of butt panel)
'   - Minifix M6 Sleeve    : Dia 10.0 mm x Depth 12.0 mm (face of host panel)
'   - Wooden Dowel (8x30)  : Dia  8.0 mm x Depth 20.0 mm (edge of butt panel)
'                          + Dia  8.0 mm x Depth 12.0 mm (face of host panel)
'
' Usage:
'   1. Open a Multi-Body Part (.SLDPRT).
'   2. Select TWO planar faces (hold Ctrl):
'        - Selection 1: Flat face of the BUTT panel where the Dia 15 mm cam
'                       pocket should be drilled (typically the inside face).
'        - Selection 2: Flat face of the HOST panel that the butt panel meets.
'   3. Run this macro (main).
' =============================================================================

' ---- Unit Conversion --------------------------------------------------------
Private Const MM_TO_M As Double = 0.001
Private Const M_TO_MM As Double = 1000#

' ---- Hardware Dimensions (mm) -----------------------------------------------
Private Const BOARD_THICKNESS_NOMINAL_MM As Double = 18#

' Minifix Cam (Body A - Cam Face)
Private Const CAM_DIA_MM As Double = 15#
Private Const CAM_DEPTH_MM As Double = 13.5
Private Const BOLT_SETBACK_B_MM As Double = 34#

' Minifix Connecting Bolt Pass-Through (Body A - Butt Edge Face)
Private Const BOLT_SHAFT_DIA_MM As Double = 6#
Private Const BOLT_SHAFT_DEPTH_MM As Double = 34#

' Minifix M6 Sleeve / Bushing (Body B - Host Face)
Private Const SLEEVE_DIA_MM As Double = 10#
Private Const SLEEVE_DEPTH_MM As Double = 12#

' Wooden Dowel 8x30 mm (Total depth = 20 + 12 = 32 mm -> 2 mm glue clearance)
Private Const DOWEL_DIA_MM As Double = 8#
Private Const DOWEL_EDGE_DEPTH_MM As Double = 20#
Private Const DOWEL_FACE_DEPTH_MM As Double = 12#

' ---- Layout & Spacing Rules (mm) --------------------------------------------
Private Const EDGE_MARGIN_MM As Double = 50#         ' Distance from joint ends to outer Minifix
Private Const SHORT_EDGE_MARGIN_MM As Double = 37#   ' Margin used for narrow joints (100-180 mm)
Private Const DOWEL_OFFSET_MM As Double = 32#        ' System-32 offset from Minifix to paired Dowel
Private Const MAX_MINIFIX_SPACING_MM As Double = 350# ' Max span between adjacent Minifixes
Private Const MIN_HOLE_CLEARANCE_MM As Double = 24#  ' Min center-to-center distance between any two holes
Private Const ADD_INTERMEDIATE_DOWELS As Boolean = True

' ---- Tolerances & Behavior --------------------------------------------------
Private Const CONTACT_TOL_MM As Double = 0.5         ' Max allowed gap between butt edge and host face
Private Const NORMAL_TOL As Double = 0.01            ' Dot-product tolerance for perpendicular/parallel check
Private Const SHOW_CONFIRMATION_DIALOG As Boolean = True

' ---- SolidWorks Constants ---------------------------------------------------
Private Const SW_DOC_PART As Long = 1
Private Const SW_SEL_FACES As Long = 2
Private Const SW_END_COND_BLIND As Long = 0
Private Const SW_START_SKETCH_PLANE As Long = 0
Private Const FEATURE_SCOPE_BODY_MARK As Long = 8

' ---- Geometry Container -----------------------------------------------------
Private Type JointInfo
    BodyA As SldWorks.Body2       ' Butt panel (receives cam, bolt shaft, dowel edge holes)
    BodyB As SldWorks.Body2       ' Host panel (receives M6 sleeve, dowel face holes)
    CamFace As SldWorks.Face2     ' Selected flat face on BodyA
    ButtFaceA As SldWorks.Face2   ' Contact edge face on BodyA
    HostFace As SldWorks.Face2    ' Selected flat face on BodyB
    NCam(2) As Double             ' Outward unit normal of CamFace
    NHost(2) As Double            ' Outward unit normal of HostFace (points toward BodyA)
    UAxis(2) As Double            ' Unit vector along joint length
    Origin(2) As Double           ' Point on intersection line of CamFace and HostFace planes
    ThicknessA As Double          ' Measured thickness of BodyA (m)
    UMin As Double                ' Start of contact overlap along UAxis (m)
    UMax As Double                ' End of contact overlap along UAxis (m)
    JointLength As Double         ' UMax - UMin (m)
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
        MsgBox "No active SolidWorks document found.", vbExclamation, "Minifix & Dowel Generator"
        Exit Sub
    End If

    If swModel.GetType <> SW_DOC_PART Then
        MsgBox "This macro requires an active Multi-Body Part (.SLDPRT) document.", vbExclamation, "Minifix & Dowel Generator"
        Exit Sub
    End If

    Set swPart = swModel
    Set swSelMgr = swModel.SelectionManager

    If swSelMgr.GetSelectedObjectCount2(-1) <> 2 Then
        MsgBox "Please select exactly TWO planar faces (hold Ctrl):" & vbCrLf & vbCrLf & _
               "1. Flat face of the BUTT panel (where the Dia 15 mm Minifix cam goes)." & vbCrLf & _
               "2. Flat face of the HOST panel that the butt panel meets.", _
               vbInformation, "Minifix & Dowel Generator"
        Exit Sub
    End If

    If swSelMgr.GetSelectedObjectType3(1, -1) <> SW_SEL_FACES Or _
       swSelMgr.GetSelectedObjectType3(2, -1) <> SW_SEL_FACES Then
        MsgBox "Both selections must be planar faces.", vbExclamation, "Minifix & Dowel Generator"
        Exit Sub
    End If

    Dim swFace1 As SldWorks.Face2
    Dim swFace2 As SldWorks.Face2
    Set swFace1 = swSelMgr.GetSelectedObject6(1, -1)
    Set swFace2 = swSelMgr.GetSelectedObject6(2, -1)

    ' Analyze joint geometry
    Dim joint As JointInfo
    Dim errMsg As String
    If Not AnalyzeJoint(swFace1, swFace2, joint, errMsg) Then
        MsgBox "Cannot process joint:" & vbCrLf & vbCrLf & errMsg, vbExclamation, "Minifix & Dowel Generator"
        Exit Sub
    End If

    ' Calculate connector positions along the joint (in meters along UAxis)
    Dim mfPos() As Double
    Dim dwPos() As Double
    Dim mfCount As Long
    Dim dwCount As Long
    ComputeConnectorLayout joint.UMin, joint.UMax, mfPos, mfCount, dwPos, dwCount

    If mfCount = 0 Then
        MsgBox "Joint length (" & Format$(joint.JointLength * M_TO_MM, "0.0") & " mm) is too short for a Minifix connector.", _
               vbExclamation, "Minifix & Dowel Generator"
        Exit Sub
    End If

    ' Warn if measured thickness differs significantly from nominal 18 mm
    Dim thickMM As Double
    thickMM = joint.ThicknessA * M_TO_MM
    Dim thickWarn As String
    thickWarn = ""
    If Abs(thickMM - BOARD_THICKNESS_NOMINAL_MM) > 0.5 Then
        thickWarn = vbCrLf & "WARNING: Butt panel thickness is " & Format$(thickMM, "0.0") & _
                    " mm (nominal is " & Format$(BOARD_THICKNESS_NOMINAL_MM, "0.0") & " mm)." & _
                    " Edge holes will still be centered at " & Format$(thickMM / 2#, "0.00") & " mm."
    End If

    If SHOW_CONFIRMATION_DIALOG Then
        Dim summary As String
        summary = "Joint detected successfully:" & vbCrLf & vbCrLf & _
                  "  Joint Length      : " & Format$(joint.JointLength * M_TO_MM, "0.0") & " mm" & vbCrLf & _
                  "  Butt Panel Thick. : " & Format$(thickMM, "0.0") & " mm" & vbCrLf & _
                  "  Minifix Sets      : " & CStr(mfCount) & " (Cam D" & CAM_DIA_MM & "x" & CAM_DEPTH_MM & _
                  ", B=" & BOLT_SETBACK_B_MM & ", Bolt D" & BOLT_SHAFT_DIA_MM & ", Sleeve D" & SLEEVE_DIA_MM & "x" & SLEEVE_DEPTH_MM & ")" & vbCrLf & _
                  "  Wooden Dowels     : " & CStr(dwCount) & " (D" & DOWEL_DIA_MM & "x" & DOWEL_EDGE_DEPTH_MM & "/" & DOWEL_FACE_DEPTH_MM & ")" & _
                  thickWarn & vbCrLf & vbCrLf & _
                  "Proceed with drilling holes?"

        If MsgBox(summary, vbYesNo + vbQuestion, "Minifix & Dowel Generator") <> vbYes Then
            Exit Sub
        End If
    End If

    ' Build all cuts inside a single undoable operation
    Dim jointIndex As Long
    jointIndex = GetNextJointIndex(swPart)

    swModel.Extension.StartRecordingUndoObject

    Dim ok As Boolean
    ok = BuildAllJointHoles(swApp, swModel, swPart, joint, mfPos, mfCount, dwPos, dwCount, jointIndex, errMsg)

    swModel.Extension.FinishRecordingUndoObject2 "Minifix & Dowel Joint J" & CStr(jointIndex), False

    If Not ok Then
        MsgBox "An error occurred while creating holes:" & vbCrLf & vbCrLf & errMsg & vbCrLf & vbCrLf & _
               "You can press Ctrl+Z to undo the operation.", vbCritical, "Minifix & Dowel Generator"
        Exit Sub
    End If

    swModel.ClearSelection2 True
    swModel.EditRebuild3

    MsgBox "Joint J" & CStr(jointIndex) & " completed: " & CStr(mfCount) & " Minifix set(s) and " & _
           CStr(dwCount) & " dowel(s) drilled.", vbInformation, "Minifix & Dowel Generator"
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not swModel Is Nothing Then
        swModel.Extension.FinishRecordingUndoObject2 "Minifix & Dowel Joint (Aborted)", False
    End If
    MsgBox "Unexpected error (" & Err.Number & "): " & Err.Description, vbCritical, "Minifix & Dowel Generator"
End Sub

' =============================================================================
' Joint Geometry Analysis
' =============================================================================
Private Function AnalyzeJoint( _
    ByVal swCamFace As SldWorks.Face2, _
    ByVal swHostFace As SldWorks.Face2, _
    ByRef joint As JointInfo, _
    ByRef errMsg As String) As Boolean

    AnalyzeJoint = False

    Dim swBodyA As SldWorks.Body2
    Dim swBodyB As SldWorks.Body2
    Set swBodyA = swCamFace.GetBody
    Set swBodyB = swHostFace.GetBody

    If swBodyA Is Nothing Or swBodyB Is Nothing Then
        errMsg = "Could not resolve solid bodies from the selected faces."
        Exit Function
    End If

    If swBodyA.Name = swBodyB.Name Then
        errMsg = "Both selected faces belong to the same solid body (" & swBodyA.Name & ")." & vbCrLf & _
                 "Please select faces on two separate panel bodies."
        Exit Function
    End If

    ' Verify both faces are planar
    Dim surfCam As SldWorks.Surface
    Dim surfHost As SldWorks.Surface
    Set surfCam = swCamFace.GetSurface
    Set surfHost = swHostFace.GetSurface

    If Not surfCam.IsPlane Or Not surfHost.IsPlane Then
        errMsg = "Both selected faces must be flat (planar)."
        Exit Function
    End If

    ' Outward normals
    Dim vNCam As Variant
    Dim vNHost As Variant
    vNCam = swCamFace.Normal
    vNHost = swHostFace.Normal

    Dim nCam(2) As Double
    Dim nHost(2) As Double
    nCam(0) = vNCam(0): nCam(1) = vNCam(1): nCam(2) = vNCam(2)
    nHost(0) = vNHost(0): nHost(1) = vNHost(1): nHost(2) = vNHost(2)
    VecNormalize nCam
    VecNormalize nHost

    ' Check perpendicularity
    If Abs(VecDot(nCam, nHost)) > NORMAL_TOL Then
        errMsg = "Selected faces are not perpendicular (90 degrees)." & vbCrLf & _
                 "Selection 1 must be the flat cam face of the butt panel, and Selection 2 must be the receiving face of the host panel."
        Exit Function
    End If

    ' Root points on planes
    Dim camParams As Variant
    Dim hostParams As Variant
    camParams = surfCam.PlaneParams
    hostParams = surfHost.PlaneParams

    Dim pCam(2) As Double
    Dim pHost(2) As Double
    pCam(0) = camParams(3): pCam(1) = camParams(4): pCam(2) = camParams(5)
    pHost(0) = hostParams(3): pHost(1) = hostParams(4): pHost(2) = hostParams(5)

    ' Joint axis U = nCam x nHost
    Dim uAxis(2) As Double
    VecCross nCam, nHost, uAxis
    VecNormalize uAxis

    ' Compute an origin point lying on BOTH planes (CamFace plane and HostFace plane):
    ' Since nCam . nHost = 0:
    '   Origin = (pCam . nCam) * nCam + (pHost . nHost) * nHost
    Dim dCam As Double
    Dim dHost As Double
    dCam = VecDot(pCam, nCam)
    dHost = VecDot(pHost, nHost)

    Dim origin(2) As Double
    origin(0) = dCam * nCam(0) + dHost * nHost(0)
    origin(1) = dCam * nCam(1) + dHost * nHost(1)
    origin(2) = dCam * nCam(2) + dHost * nHost(2)

    ' HostFace span along UAxis
    Dim uMinB As Double
    Dim uMaxB As Double
    If Not GetFaceSpanAlongAxis(swHostFace, origin, uAxis, uMinB, uMaxB) Then
        errMsg = "Could not measure boundary of the host panel face."
        Exit Function
    End If

    ' Find the butt edge face on BodyA that contacts HostFace
    Dim swButtFace As SldWorks.Face2
    Dim uMinOverlap As Double
    Dim uMaxOverlap As Double
    Set swButtFace = FindContactButtFace(swBodyA, pHost, nHost, origin, uAxis, uMinB, uMaxB, uMinOverlap, uMaxOverlap)

    If swButtFace Is Nothing Then
        errMsg = "Could not find a contacting butt edge face on the first panel (" & swBodyA.Name & ") touching the second panel (" & swBodyB.Name & ")." & vbCrLf & _
                 "Check that:" & vbCrLf & _
                 "  - Selection 1 is the butt panel's cam face (and Selection 2 is the host panel's receiving face)." & vbCrLf & _
                 "  - The two panels actually touch (gap <= " & CONTACT_TOL_MM & " mm)."
        Exit Function
    End If

    ' Measure BodyA thickness along -nCam using ButtFaceA vertices
    Dim negNCam(2) As Double
    negNCam(0) = -nCam(0): negNCam(1) = -nCam(1): negNCam(2) = -nCam(2)

    Dim tMin As Double
    Dim tMax As Double
    If Not GetFaceSpanAlongAxis(swButtFace, origin, negNCam, tMin, tMax) Then
        errMsg = "Could not measure thickness of the butt panel."
        Exit Function
    End If

    Dim thicknessA As Double
    thicknessA = tMax - tMin
    If thicknessA < 0.005 Then
        errMsg = "Measured butt panel thickness (" & Format$(thicknessA * M_TO_MM, "0.0") & " mm) is too small."
        Exit Function
    End If

    ' Populate JointInfo
    Set joint.BodyA = swBodyA
    Set joint.BodyB = swBodyB
    Set joint.CamFace = swCamFace
    Set joint.ButtFaceA = swButtFace
    Set joint.HostFace = swHostFace

    Dim i As Long
    For i = 0 To 2
        joint.NCam(i) = nCam(i)
        joint.NHost(i) = nHost(i)
        joint.UAxis(i) = uAxis(i)
        joint.Origin(i) = origin(i)
    Next i

    joint.ThicknessA = thicknessA
    joint.UMin = uMinOverlap
    joint.UMax = uMaxOverlap
    joint.JointLength = uMaxOverlap - uMinOverlap

    AnalyzeJoint = True
End Function

' Finds the planar face on BodyA whose outward normal is opposite to nHost,
' lies on the HostFace plane (within CONTACT_TOL_MM), and maximizes overlap along uAxis.
Private Function FindContactButtFace( _
    ByVal swBodyA As SldWorks.Body2, _
    ByRef pHost() As Double, _
    ByRef nHost() As Double, _
    ByRef origin() As Double, _
    ByRef uAxis() As Double, _
    ByVal uMinB As Double, _
    ByVal uMaxB As Double, _
    ByRef bestUMin As Double, _
    ByRef bestUMax As Double) As SldWorks.Face2

    Set FindContactButtFace = Nothing
    Dim bestOverlap As Double
    bestOverlap = 0#

    Dim tolM As Double
    tolM = CONTACT_TOL_MM * MM_TO_M

    Dim swFace As SldWorks.Face2
    Set swFace = swBodyA.GetFirstFace

    Do While Not swFace Is Nothing
        Dim swSurf As SldWorks.Surface
        Set swSurf = swFace.GetSurface

        If swSurf.IsPlane Then
            Dim vN As Variant
            vN = swFace.Normal
            Dim nF(2) As Double
            nF(0) = vN(0): nF(1) = vN(1): nF(2) = vN(2)
            VecNormalize nF

            ' Outward normal of butt edge must point opposite to HostFace outward normal
            If VecDot(nF, nHost) < (-1# + NORMAL_TOL) Then
                Dim fParams As Variant
                fParams = swSurf.PlaneParams
                Dim pF(2) As Double
                pF(0) = fParams(3): pF(1) = fParams(4): pF(2) = fParams(5)

                Dim diff(2) As Double
                diff(0) = pF(0) - pHost(0)
                diff(1) = pF(1) - pHost(1)
                diff(2) = pF(2) - pHost(2)

                Dim planeDist As Double
                planeDist = Abs(VecDot(diff, nHost))

                If planeDist <= tolM Then
                    Dim uMinA As Double
                    Dim uMaxA As Double
                    If GetFaceSpanAlongAxis(swFace, origin, uAxis, uMinA, uMaxA) Then
                        Dim ovMin As Double
                        Dim ovMax As Double
                        ovMin = MaxDbl(uMinA, uMinB)
                        ovMax = MinDbl(uMaxA, uMaxB)

                        If (ovMax - ovMin) > bestOverlap Then
                            bestOverlap = ovMax - ovMin
                            bestUMin = ovMin
                            bestUMax = ovMax
                            Set FindContactButtFace = swFace
                        End If
                    End If
                End If
            End If
        End If

        Set swFace = swFace.GetNextFace
    Loop
End Function

' Projects the outer loop vertices of a face onto a given axis relative to origin.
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
            If Not IsEmpty(vVerts) Then
                Dim i As Long
                For i = LBound(vVerts) To UBound(vVerts)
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
        Set swLoop = swLoop.GetNext
    Loop

    GetFaceSpanAlongAxis = foundAny
End Function

' =============================================================================
' Connector Layout Calculation
' =============================================================================
' Computes symmetric Minifix and Wooden Dowel positions along [uMin, uMax] (meters).
Private Sub ComputeConnectorLayout( _
    ByVal uMin As Double, _
    ByVal uMax As Double, _
    ByRef mfPos() As Double, _
    ByRef mfCount As Long, _
    ByRef dwPos() As Double, _
    ByRef dwCount As Long)

    Dim lengthMM As Double
    lengthMM = (uMax - uMin) * M_TO_MM

    mfCount = 0
    dwCount = 0

    If lengthMM < 50# Then
        Exit Sub
    End If

    ' Case 1: Very narrow joint (50 mm <= L < 100 mm) -> 1 centered Minifix, no dowel
    If lengthMM < 100# Then
        ReDim mfPos(0)
        mfPos(0) = (uMin + uMax) * 0.5
        mfCount = 1
        Exit Sub
    End If

    ' Case 2: Short joint (100 mm <= L < 180 mm) -> 2 Minifixes + optional 1 center dowel
    If lengthMM < 180# Then
        Dim sm As Double
        sm = SHORT_EDGE_MARGIN_MM * MM_TO_M
        ReDim mfPos(1)
        mfPos(0) = uMin + sm
        mfPos(1) = uMax - sm
        mfCount = 2

        Dim midU As Double
        midU = (uMin + uMax) * 0.5
        If ((midU - mfPos(0)) * M_TO_MM) >= MIN_HOLE_CLEARANCE_MM Then
            ReDim dwPos(0)
            dwPos(0) = midU
            dwCount = 1
        End If
        Exit Sub
    End If

    ' Case 3: Standard & long joints (L >= 180 mm)
    Dim marginM As Double
    Dim dowelOffM As Double
    marginM = EDGE_MARGIN_MM * MM_TO_M
    dowelOffM = DOWEL_OFFSET_MM * MM_TO_M

    Dim firstMF As Double
    Dim lastMF As Double
    firstMF = uMin + marginM
    lastMF = uMax - marginM

    Dim spanMM As Double
    spanMM = (lastMF - firstMF) * M_TO_MM

    ' Determine number of Minifix intervals so spacing <= MAX_MINIFIX_SPACING_MM
    Dim intervals As Long
    intervals = Int(spanMM / MAX_MINIFIX_SPACING_MM)
    If (spanMM - intervals * MAX_MINIFIX_SPACING_MM) > 0.001 Then
        intervals = intervals + 1
    End If
    If intervals < 1 Then intervals = 1

    mfCount = intervals + 1
    ReDim mfPos(mfCount - 1)

    Dim stepM As Double
    stepM = (lastMF - firstMF) / CDbl(intervals)

    Dim i As Long
    For i = 0 To mfCount - 1
        mfPos(i) = firstMF + CDbl(i) * stepM
    Next i

    ' Place dowels:
    '   - Outer Minifixes get a paired dowel 32 mm inward
    '   - Intermediate Minifixes (if enabled) get a dowel 32 mm offset if clear
    Dim tempDw() As Double
    ReDim tempDw(mfCount * 2)

    ' Left outer dowel (inward from firstMF)
    TryAddDowel firstMF + dowelOffM, mfPos, mfCount, tempDw, dwCount

    ' Right outer dowel (inward from lastMF)
    TryAddDowel lastMF - dowelOffM, mfPos, mfCount, tempDw, dwCount

    ' Optional dowels near intermediate Minifixes
    If ADD_INTERMEDIATE_DOWELS And mfCount > 2 Then
        For i = 1 To mfCount - 2
            ' Place dowel symmetrically at midpoint of adjacent spans or 32 mm offset
            TryAddDowel mfPos(i) + dowelOffM, mfPos, mfCount, tempDw, dwCount
        Next i
    End If

    If dwCount > 0 Then
        ReDim dwPos(dwCount - 1)
        For i = 0 To dwCount - 1
            dwPos(i) = tempDw(i)
        Next i
    End If
End Sub

Private Sub TryAddDowel( _
    ByVal candidateU As Double, _
    ByRef mfPos() As Double, _
    ByVal mfCount As Long, _
    ByRef dwList() As Double, _
    ByRef dwCount As Long)

    Dim minClearM As Double
    minClearM = MIN_HOLE_CLEARANCE_MM * MM_TO_M

    Dim i As Long
    For i = 0 To mfCount - 1
        If Abs(candidateU - mfPos(i)) < minClearM Then Exit Sub
    Next i

    For i = 0 To dwCount - 1
        If Abs(candidateU - dwList(i)) < minClearM Then Exit Sub
    Next i

    dwList(dwCount) = candidateU
    dwCount = dwCount + 1
End Sub

' =============================================================================
' Hole Feature Creation
' =============================================================================
Private Function BuildAllJointHoles( _
    ByVal swApp As SldWorks.SldWorks, _
    ByVal swModel As SldWorks.ModelDoc2, _
    ByVal swPart As SldWorks.PartDoc, _
    ByRef joint As JointInfo, _
    ByRef mfPos() As Double, _
    ByVal mfCount As Long, _
    ByRef dwPos() As Double, _
    ByVal dwCount As Long, _
    ByVal jointIdx As Long, _
    ByRef errMsg As String) As Boolean

    BuildAllJointHoles = False

    Dim halfThick As Double
    halfThick = joint.ThicknessA * 0.5

    Dim pts() As Double
    Dim i As Long
    Dim suffix As String
    suffix = "_J" & CStr(jointIdx)

    ' 1. Minifix Cam Pockets (Dia 15 x 13.5 mm) on BodyA CamFace
    ReDim pts(mfCount - 1, 2)
    For i = 0 To mfCount - 1
        ComputePoint3D joint.Origin, joint.UAxis, mfPos(i), _
                       joint.NHost, BOLT_SETBACK_B_MM * MM_TO_M, _
                       joint.NCam, 0#, pts, i
    Next i
    If Not CreateScopedHoleCut(swApp, swModel, swPart, joint.CamFace, joint.BodyA, _
                               pts, mfCount, CAM_DIA_MM * 0.5 * MM_TO_M, CAM_DEPTH_MM * MM_TO_M, _
                               "MF_Cam_D" & CStr(CAM_DIA_MM) & suffix, errMsg) Then
        Exit Function
    End If

    ' 2. Minifix Bolt Shaft Holes (Dia 6 x 34 mm) on BodyA ButtFaceA
    ReDim pts(mfCount - 1, 2)
    For i = 0 To mfCount - 1
        ComputePoint3D joint.Origin, joint.UAxis, mfPos(i), _
                       joint.NHost, 0#, _
                       joint.NCam, -halfThick, pts, i
    Next i
    If Not CreateScopedHoleCut(swApp, swModel, swPart, joint.ButtFaceA, joint.BodyA, _
                               pts, mfCount, BOLT_SHAFT_DIA_MM * 0.5 * MM_TO_M, BOLT_SHAFT_DEPTH_MM * MM_TO_M, _
                               "MF_Bolt_D" & CStr(BOLT_SHAFT_DIA_MM) & suffix, errMsg) Then
        Exit Function
    End If

    ' 3. Minifix M6 Sleeve / Bushing Holes (Dia 10 x 12 mm) on BodyB HostFace
    If Not CreateScopedHoleCut(swApp, swModel, swPart, joint.HostFace, joint.BodyB, _
                               pts, mfCount, SLEEVE_DIA_MM * 0.5 * MM_TO_M, SLEEVE_DEPTH_MM * MM_TO_M, _
                               "MF_Sleeve_D" & CStr(SLEEVE_DIA_MM) & suffix, errMsg) Then
        Exit Function
    End If

    ' 4 & 5. Wooden Dowel Holes (Dia 8x30 mm -> 20 mm on BodyA edge + 12 mm on BodyB face)
    If dwCount > 0 Then
        ReDim pts(dwCount - 1, 2)
        For i = 0 To dwCount - 1
            ComputePoint3D joint.Origin, joint.UAxis, dwPos(i), _
                           joint.NHost, 0#, _
                           joint.NCam, -halfThick, pts, i
        Next i

        If Not CreateScopedHoleCut(swApp, swModel, swPart, joint.ButtFaceA, joint.BodyA, _
                                   pts, dwCount, DOWEL_DIA_MM * 0.5 * MM_TO_M, DOWEL_EDGE_DEPTH_MM * MM_TO_M, _
                                   "DW_Edge_D" & CStr(DOWEL_DIA_MM) & suffix, errMsg) Then
            Exit Function
        End If

        If Not CreateScopedHoleCut(swApp, swModel, swPart, joint.HostFace, joint.BodyB, _
                                   pts, dwCount, DOWEL_DIA_MM * 0.5 * MM_TO_M, DOWEL_FACE_DEPTH_MM * MM_TO_M, _
                                   "DW_Face_D" & CStr(DOWEL_DIA_MM) & suffix, errMsg) Then
            Exit Function
        End If
    End If

    BuildAllJointHoles = True
End Function

' Creates a sketch on targetFace, draws circles at the 3D points using ModelToSketchTransform,
' and performs an Extruded Cut strictly scoped to targetBody.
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

    ' Select target planar face and start sketch
    swModel.ClearSelection2 True
    Dim swFaceEnt As SldWorks.Entity
    Set swFaceEnt = targetFace
    If Not swFaceEnt.Select4(False, Nothing) Then
        errMsg = "Failed to select face for feature '" & featName & "'."
        Exit Function
    End If

    swSketchMgr.InsertSketch True

    Dim swSketch As SldWorks.Sketch
    Set swSketch = swSketchMgr.ActiveSketch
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

    ' Close sketch
    swSketchMgr.InsertSketch True

    ' Retrieve the newly created sketch feature
    Dim swSketchFeat As SldWorks.Feature
    Set swSketchFeat = swPart.FeatureByPositionReverse(0)
    If swSketchFeat Is Nothing Then
        errMsg = "Could not locate newly created sketch for '" & featName & "'."
        Exit Function
    End If

    ' Select sketch (Mark 0) and target solid body (Mark 8) for Feature Scope
    Dim swCutFeat As SldWorks.Feature
    Set swCutFeat = ExecuteBodyScopedCut(swModel, swFeatMgr, swSelMgr, swSketchFeat, targetBody, depthM, False)

    ' Fallback: if cut direction went away from solid, flip Dir = True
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

Private Function GetNextJointIndex(ByVal swPart As SldWorks.PartDoc) As Long
    Dim idx As Long
    idx = 1
    Do While Not swPart.FeatureByName("MF_Cam_D" & CStr(CAM_DIA_MM) & "_J" & CStr(idx)) Is Nothing
        idx = idx + 1
    Loop
    GetNextJointIndex = idx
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
