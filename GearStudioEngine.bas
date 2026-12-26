Attribute VB_Name = "GearStudioEngine"
Option Explicit

Private Const PI As Double = 3.14159265358979
Private Const CAD_TOL As Double = 0.02       ' mm, transverse chord tolerance
Private Const MAX_EDGES As Long = 3500      ' per detailed part
Private Const MAX_TEETH As Long = 300
Private Const APP_ERROR As Long = vbObjectError + 710
Private stage As String
Private reportText As String

Private Type SpurGear
    Teeth As Long
    Width As Double
    Bore As Double
    PitchR As Double
    baseR As Double
    TipR As Double
    RootR As Double
    HalfThickness As Double
    InvoluteOffset As Double
    TStart As Double
    TTip As Double
    StartAngle As Double
    TipAngle As Double
End Type

Private Type SpurMesh
    G1 As SpurGear
    G2 As SpurGear
    modMM As Double
    AlphaDeg As Double
    backlash As Double
    center As Double
    Ratio As Double
    ContactRatio As Double
    Clearance As Double
End Type

Private Sub Fail(ByVal message As String)
    Err.Raise APP_ERROR, "GearGenerator", message
End Sub

Public Sub CATMain()
    GearStudio
End Sub

Public Sub GearStudio()
    UserForm1.Show
End Sub



Private Function Num(ByRef fields As Variant, ByVal index As Long) As Double
    Dim raw As String, ch As String
    Dim i As Long, digits As Long, dots As Long
    raw = Replace(Trim$(CStr(fields(index))), ",", ".")
    If Len(raw) = 0 Or Len(raw) > 18 Then Fail "Invalid field " & (index + 1) & "."
    For i = 1 To Len(raw)
        ch = Mid$(raw, i, 1)
        Select Case ch
            Case "0" To "9": digits = digits + 1
            Case ".": dots = dots + 1
            Case "+", "-"
                If i <> 1 Then Fail "Invalid sign in field " & (index + 1) & "."
            Case Else
                Fail "Use a decimal point in field " & (index + 1) & "."
        End Select
    Next i
    If digits = 0 Or dots > 1 Then Fail "Invalid number in field " & (index + 1) & "."
    Num = Val(raw)
End Function

Private Function IntegerField(ByRef fields As Variant, ByVal index As Long, _
                              ByVal lo As Long, ByVal hi As Long) As Long
    Dim value As Double
    value = Num(fields, index)
    If value < lo Or value > hi Or value <> Fix(value) Then
        Fail "Field " & (index + 1) & " must be an integer from " & lo & " to " & hi & "."
    End If
    IntegerField = CLng(value)
End Function

Private Function F(ByVal value As Double) As String
    F = Format$(value, "0.0000")
End Function

Private Function Ceil(ByVal value As Double) As Long
    Ceil = CLng(-Int(-value))
End Function

Private Function MinD(ByVal a As Double, ByVal b As Double) As Double
    MinD = a
    If b < a Then MinD = b
End Function

Private Function MaxD(ByVal a As Double, ByVal b As Double) As Double
    MaxD = a
    If b > a Then MaxD = b
End Function

Private Function InvParameter(ByVal baseR As Double, ByVal radius As Double) As Double
    InvParameter = Sqr(MaxD(0#, (radius / baseR) ^ 2 - 1#))
End Function

Private Function ToothHalfAngle(ByRef gear As SpurGear, ByVal t As Double) As Double
    ToothHalfAngle = gear.InvoluteOffset - (t - Atn(t))
End Function

Private Function SetSpurGear(ByRef gear As SpurGear, ByVal modMM As Double, _
                             ByVal alpha As Double, ByVal backlash As Double) As String
    gear.PitchR = modMM * gear.Teeth / 2#
    gear.baseR = gear.PitchR * Cos(alpha)
    gear.TipR = gear.PitchR + modMM
    gear.RootR = gear.PitchR - 1.25 * modMM

    If gear.Width <= 0# Or gear.Bore < 0# Or gear.Bore >= 2# * gear.RootR Then
        SetSpurGear = "Face width must be positive and bore must fit inside the root."
        Exit Function
    End If

    gear.HalfThickness = (PI * modMM / 2# - backlash / 2#) / (2# * gear.PitchR)
    gear.InvoluteOffset = gear.HalfThickness + Tan(alpha) - alpha
    gear.TStart = InvParameter(gear.baseR, MaxD(gear.RootR, gear.baseR))
    gear.TTip = InvParameter(gear.baseR, gear.TipR)
    gear.StartAngle = ToothHalfAngle(gear, gear.TStart)
    gear.TipAngle = ToothHalfAngle(gear, gear.TTip)

    If gear.TipAngle <= 0# Or gear.StartAngle >= PI / gear.Teeth Then
        SetSpurGear = "Zero or negative tip thickness or root-space width."
    End If
End Function

Private Function ValidateSpur(ByRef mesh As SpurMesh) As String
    Dim alpha As Double, aPath As Double, bPath As Double, baseSpan As Double
    Dim minTeeth As Double, problem As String

    If mesh.modMM < 0.1 Or mesh.modMM > 50# Or _
       mesh.AlphaDeg < 15# Or mesh.AlphaDeg > 30# Then
        ValidateSpur = "Supported module is 0.1 to 50 mm and pressure angle is 15 to 30 deg."
        Exit Function
    End If
    If mesh.backlash < 0# Or mesh.backlash >= PI * mesh.modMM Then
        ValidateSpur = "Backlash must be nonnegative and leave positive pitch thickness."
        Exit Function
    End If

    alpha = mesh.AlphaDeg * PI / 180#
    minTeeth = 2# / Sin(alpha) ^ 2
    If MinD(mesh.G1.Teeth, mesh.G2.Teeth) + 0.000000001 < minTeeth Then
        ValidateSpur = "Tooth count fails the zero-shift, full-depth rack undercut screen."
        Exit Function
    End If

    problem = SetSpurGear(mesh.G1, mesh.modMM, alpha, mesh.backlash)
    If Len(problem) = 0 Then
        problem = SetSpurGear(mesh.G2, mesh.modMM, alpha, mesh.backlash)
    End If
    If Len(problem) > 0 Then
        ValidateSpur = problem
        Exit Function
    End If

    mesh.center = mesh.G1.PitchR + mesh.G2.PitchR
    mesh.Ratio = CDbl(mesh.G2.Teeth) / mesh.G1.Teeth
    mesh.Clearance = 0.25 * mesh.modMM
    aPath = mesh.G1.baseR * mesh.G1.TTip
    bPath = mesh.G2.baseR * mesh.G2.TTip
    baseSpan = mesh.center * Sin(alpha)
    mesh.ContactRatio = (aPath + bPath - baseSpan) / (PI * mesh.modMM * Cos(alpha))

    If baseSpan - bPath < mesh.G1.baseR * mesh.G1.TStart - 0.00000001 Or _
       baseSpan - aPath < mesh.G2.baseR * mesh.G2.TStart - 0.00000001 Then
        ValidateSpur = "The theoretical path extends below a usable involute flank."
    ElseIf mesh.ContactRatio <= 1# Then
        ValidateSpur = "Transverse contact ratio must exceed 1."
    End If
End Function

Public Function SearchGears(ByVal fields As Variant, ByVal blanks As Variant) As Collection
    Dim mesh As SpurMesh, results As New Collection
    Dim sizes As Variant, size As Variant, item As Variant, other As Variant
    Dim center As Double, moduleLock As Double, target As Double, tolerance As Double
    Dim limitOD As Double, countExact As Double, ratio As Double, errorPct As Double
    Dim minZ As Long, maxZ As Long, sumZ As Long, z1 As Long, z2 As Long, i As Long

    ReadBlank mesh, blanks
    center = Num(fields, 0)
    moduleLock = Num(fields, 1)
    target = Num(fields, 2)
    tolerance = Num(fields, 3)
    minZ = IntegerField(fields, 4, 3, MAX_TEETH)
    maxZ = IntegerField(fields, 5, minZ, MAX_TEETH)
    limitOD = Num(fields, 6)
    mesh.AlphaDeg = Num(fields, 7)
    If center <= 0# Or target <= 0# Or tolerance < 0# Or limitOD < 0# Then
        Fail "Check the center, target ratio, and limits."
    End If
    If moduleLock <> 0# And (moduleLock < 0.1 Or moduleLock > 50#) Then
        Fail "Enter zero to search modules or a module from 0.1 to 50 mm."
    End If
    If mesh.AlphaDeg < 15# Or mesh.AlphaDeg > 30# Then Fail "Enter 15 to 30 degrees."
    sizes = Array(1#, 1.25, 1.5, 2#, 2.5, 3#, 4#, 5#, 6#, 8#, 10#, 12#, 16#, 20#)
    If moduleLock > 0# Then sizes = Array(moduleLock)
    For Each size In sizes
        mesh.ModMM = CDbl(size)
        countExact = 2# * center / mesh.ModMM
        If countExact >= 2# * minZ - 0.00000001 And countExact <= 2# * maxZ + 0.00000001 Then
            sumZ = CLng(countExact)
            If Abs(countExact - sumZ) <= 0.00000001 Then
                For z1 = minZ To maxZ
                    z2 = sumZ - z1
                    If z2 >= minZ And z2 <= maxZ Then
                        mesh.G1.Teeth = z1
                        mesh.G2.Teeth = z2
                        If Len(ValidateSpur(mesh)) = 0 Then
                            If limitOD = 0# Or 2# * MaxD(mesh.G1.TipR, mesh.G2.TipR) <= limitOD Then
                                ratio = CDbl(z2) / z1
                                errorPct = 100# * (ratio / target - 1#)
                                item = Array(z1, z2, mesh.ModMM, mesh.AlphaDeg, ratio, errorPct, tolerance)
                                i = 1
                                Do While i <= results.Count
                                    other = results(i)
                                    If Abs(errorPct) < Abs(CDbl(other(5))) Then Exit Do
                                    i = i + 1
                                Loop
                                If i <= 5 Then
                                    If i <= results.Count Then
                                        results.Add item, Before:=i
                                    Else
                                        results.Add item
                                    End If
                                    If results.Count > 5 Then results.Remove 6
                                End If
                            End If
                        End If
                    End If
                Next z1
            End If
        End If
    Next size
    Set SearchGears = results
End Function

Private Sub PrintSpur(ByRef mesh As SpurMesh, ByVal nDriver As Double, _
                      ByVal torque As Double, ByVal powerKW As Double, _
                      ByVal driver As Long)
    Dim n1 As Double, n2 As Double, t1 As Double, t2 As Double
    Dim omega As Double, ft As Double, fr As Double, fy1 As Double

    If torque < 0# Or powerKW < 0# Or (torque > 0# And powerKW > 0#) Then
        Fail "Enter one nonnegative torque or power value."
    End If
    If nDriver = 0# And (torque > 0# Or powerKW > 0#) Then
        Fail "Enter a nonzero signed speed for the running-load calculation."
    End If

    Emit String$(64, "=")
    Emit "EXTERNAL SPUR PAIR | zero profile shift | geometry/load calculation"
    Emit "m [mm]=" & F(mesh.modMM) & "  alpha [deg]=" & F(mesh.AlphaDeg)
    Emit "Center [mm]=" & F(mesh.center) & "  z2/z1=" & F(mesh.Ratio)
    Emit "Circular backlash [mm]=" & F(mesh.backlash) & _
                "  radial clearance [mm]=" & F(mesh.Clearance)
    Emit "Transverse contact ratio=" & F(mesh.ContactRatio)
    PrintGear "Gear 1", mesh.G1
    PrintGear "Gear 2", mesh.G2

    If nDriver = 0# Then
        MeshDiagnostics mesh, 0#, 0#
        Emit "Geometry only. Strength rating unavailable in this module."
        Exit Sub
    End If

    If driver = 1 Then
        n1 = nDriver
        n2 = -n1 / mesh.Ratio
    Else
        n2 = nDriver
        n1 = -n2 * mesh.Ratio
    End If
    MeshDiagnostics mesh, n1, n2
    Emit "Driver=" & driver & "  n1/n2 [rpm]=" & F(n1) & " / " & F(n2)
    If torque = 0# And powerKW = 0# Then
        Emit "Loads absent. Strength rating unavailable in this module."
        Exit Sub
    End If

    omega = Abs(nDriver) * 2# * PI / 60#
    If powerKW > 0# Then torque = 1000# * powerKW / omega
    powerKW = omega * torque / 1000#
    If driver = 1 Then
        t1 = torque
        t2 = torque * mesh.Ratio
    Else
        t1 = torque / mesh.Ratio
        t2 = torque
    End If
    ft = 1000# * t1 / mesh.G1.PitchR
    fr = ft * Tan(mesh.AlphaDeg * PI / 180#)
    fy1 = -Sgn(n1) * ft
    If driver = 2 Then fy1 = -fy1

    Emit "Normal tooth force [N]=" & F(ft / Cos(mesh.AlphaDeg * PI / 180#))
    Emit "Tangential load / overlap [N/mm]=" & F(ft / MinD(mesh.G1.Width, mesh.G2.Width))
    Emit "Ideal transmitted power [kW]=" & F(powerKW)
    Emit "Torque magnitudes [N m] G1/G2=" & F(t1) & " / " & F(t2)
    Emit "Gear 1 force XYZ [N]=" & F(-fr) & ", " & F(fy1) & ", 0"
    Emit "Gear 2 force XYZ [N]=" & F(fr) & ", " & F(-fy1) & ", 0"
    Emit "Axes +Z. Gear 2 center on +X. Strength rating unavailable."
End Sub

Private Sub PrintGear(ByVal label As String, ByRef g As SpurGear)
    Emit label & " z=" & g.Teeth & "  width/bore [mm]=" & _
                F(g.Width) & " / " & F(g.Bore)
    Emit "  Pitch/base/tip/root diameters [mm]=" & _
                F(2# * g.PitchR) & " / " & F(2# * g.baseR) & " / " & _
                F(2# * g.TipR) & " / " & F(2# * g.RootR)
    Emit "  Pitch/tip circular thickness [mm]=" & _
                F(2# * g.PitchR * g.HalfThickness) & " / " & _
                F(2# * g.TipR * g.TipAngle)
End Sub

Private Sub MakeAssembly(ByRef mesh As SpurMesh, ByVal teeth As Boolean)
    Dim xy1() As Double, xy2() As Double, count1 As Long, count2 As Long
    Dim doc1 As Object, doc2 As Object, productDoc As Object
    Dim root As Object, children As Object, second As Object, first As Object
    Dim label As String, runId As String

    runId = Format$(Now, "yymmdd_hhnnss") & "_" & CStr(CATIA.Documents.Count + 1)
    label = "EnvelopeSpur"
    If teeth Then
        label = "FacetedSpur"
        stage = "Sampling the gear outlines"
        SpurOutline mesh.G1, xy1, count1
        SpurOutline mesh.G2, xy2, count2
    End If
    stage = "Documents.Add(Part) for gear 1"
    Set doc1 = CATIA.Documents.Add("Part")
    BuildSpurPart doc1, mesh.G1, mesh, xy1, count1, "Gear1_" & mesh.G1.Teeth & "_" & runId
    stage = "Documents.Add(Part) for gear 2"
    Set doc2 = CATIA.Documents.Add("Part")
    BuildSpurPart doc2, mesh.G2, mesh, xy2, count2, "Gear2_" & mesh.G2.Teeth & "_" & runId

    stage = "Documents.Add(Product)"
    Set productDoc = CATIA.Documents.Add("Product")
    stage = "ProductDocument.Product"
    Set root = productDoc.Product
    stage = "Setting product PartNumber"
    root.PartNumber = "INCOMPLETE_" & label & "_" & runId
    stage = "Product.Products"
    Set children = root.Products
    stage = "Adding external gear 1 CATPart"
    Set first = children.AddExternalComponent(doc1)
    stage = "Adding external gear 2 CATPart"
    Set second = children.AddExternalComponent(doc2)
    stage = "Placing gear 2 with Move.Apply"
    MoveComponent second, PI - PI / mesh.G2.Teeth, mesh.Center
    stage = "Updating CATProduct"
    root.Update
    root.PartNumber = label & "_" & mesh.G1.Teeth & "_" & mesh.G2.Teeth & "_" & runId
    productDoc.Activate
End Sub

Private Sub MoveComponent(ByVal component As Object, ByVal angle As Double, _
                          ByVal centerX As Double)
    Dim c As Double, s As Double, matrix As Variant
    Dim mover As Object
    c = Cos(angle)
    s = Sin(angle)
    matrix = Array(c, s, 0#, -s, c, 0#, 0#, 0#, 1#, centerX, 0#, 0#)
    Set mover = component.Move
    mover.Apply matrix
End Sub

Private Sub BuildSpurPart(ByVal doc As Object, ByRef g As SpurGear, _
                          ByRef mesh As SpurMesh, ByRef xy() As Double, _
                          ByVal n As Long, ByVal label As String)
    Dim part As Part, body As Body, plane As Reference, sketch As Object
    Dim factory As Factory2D, pad As Pad, curve As Object, refProduct As Object
    Dim solidFactory As ShapeFactory, edge As Line2D
    Dim vertices() As Object, axes As Variant, i As Long, j As Long
    Dim editing As Boolean, number As Long, details As String
    On Error GoTo Failed

    stage = label & " | PartDocument.Part"
    Set part = doc.Part
    stage = label & " | Part.MainBody"
    Set body = part.MainBody
    stage = label & " | OriginElements.PlaneXY"
    Set plane = part.OriginElements.PlaneXY
    stage = label & " | Sketches.Add"
    Set sketch = body.Sketches.Add(plane)
    axes = Array(0#, 0#, 0#, 1#, 0#, 0#, 0#, 1#, 0#)
    stage = label & " | Sketch.SetAbsoluteAxisData"
    sketch.SetAbsoluteAxisData axes
    stage = label & " | Sketch.OpenEdition"
    Set factory = sketch.OpenEdition
    editing = True
    If n = 0 Then
        stage = label & " | envelope circle"
        Set curve = factory.CreateClosedCircle(0#, 0#, g.TipR)
    Else
        stage = label & " | creating outline vertices"
        ReDim vertices(0 To n - 1)
        For i = 0 To n - 1
            Set vertices(i) = factory.CreatePoint(xy(0, i), xy(1, i))
        Next i
        For i = 0 To n - 1
            j = (i + 1) Mod n
            stage = label & " | creating outline edge " & (i + 1)
            Set edge = factory.CreateLine(xy(0, i), xy(1, i), xy(0, j), xy(1, j))
            stage = label & " | connecting endpoints at edge " & (i + 1)
            edge.StartPoint = vertices(i)
            edge.EndPoint = vertices(j)
        Next i
    End If
    If g.Bore > 0# Then
        stage = label & " | bore circle"
        Set curve = factory.CreateClosedCircle(0#, 0#, g.Bore / 2#)
    End If
    stage = label & " | Sketch.CloseEdition"
    sketch.CloseEdition
    editing = False
    stage = label & " | Part.InWorkObject"
    part.InWorkObject = sketch
    stage = label & " | Updating sketch"
    part.UpdateObject sketch
    stage = label & " | Part.ShapeFactory"
    Set solidFactory = part.ShapeFactory
    stage = label & " | ShapeFactory.AddNewPad"
    Set pad = solidFactory.AddNewPad(sketch, g.Width)
    pad.Name = "Gear face width"

    stage = label & " | publishing calculation values"
    AddReal part, "Gear_Teeth", CDbl(g.Teeth)
    AddReal part, "Gear_Module_mm", mesh.ModMM
    AddReal part, "Gear_PressureAngle_deg", mesh.AlphaDeg
    AddReal part, "Gear_PairBacklash_mm", mesh.Backlash
    AddReal part, "Gear_PairCenter_mm", mesh.Center
    AddReal part, "Gear_PitchDiameter_mm", 2# * g.PitchR
    AddReal part, "Gear_TipDiameter_mm", 2# * g.TipR
    AddReal part, "Gear_RootDiameter_mm", 2# * g.RootR
    AddReal part, "Gear_ContactRatio", mesh.ContactRatio
    AddReal part, "Gear_BaseDiameter_mm", 2# * g.baseR
    AddReal part, "Gear_Bore_mm", g.Bore
    AddReal part, "Gear_FaceWidth_mm", g.Width
    AddReal part, "Gear_OutlineEdges", CDbl(n)
    stage = label & " | Part.Update"
    part.Update
    stage = label & " | PartDocument.Product"
    Set refProduct = doc.Product
    refProduct.PartNumber = label
    Exit Sub

Failed:
    number = Err.Number
    details = Err.Description
    On Error Resume Next
    If editing Then sketch.CloseEdition
    On Error GoTo 0
    Err.Raise number, "BuildSpurPart", details
End Sub

Private Sub AddReal(ByVal part As Object, ByVal name As String, ByVal value As Double)
    Dim param As Object
    Set param = part.Parameters.CreateReal(name, value)
End Sub

Private Sub SpurOutline(ByRef g As SpurGear, ByRef xy() As Double, ByRef count As Long)
    Dim nFlank As Long, nTip As Long, nRoot As Long, radial As Long
    Dim tooth As Long, j As Long, capacity As Long
    Dim pitch As Double, rootArc As Double, centerAngle As Double
    Dim theta As Double, t As Double, radius As Double

    pitch = 2# * PI / g.Teeth
    rootArc = pitch - 2# * g.StartAngle
    nFlank = CLng(MaxD(2#, Ceil((g.TTip - g.TStart) * Sqr(g.TipR / (8# * CAD_TOL)))))
    nTip = CLng(MaxD(2#, Ceil(2# * g.TipAngle * Sqr(g.TipR / (8# * CAD_TOL)))))
    nRoot = CLng(MaxD(2#, Ceil(rootArc * Sqr(g.RootR / (8# * CAD_TOL)))))
    If g.baseR - g.RootR > 0.00000001 Then radial = 1

    capacity = g.Teeth * (2 * nFlank + nTip + nRoot + 2 * radial)
    If capacity > MAX_EDGES Then
        Fail "This outline needs " & capacity & _
             " sketch edges. Rerun and choose the envelope representation."
    End If
    ReDim xy(0 To 1, 0 To capacity - 1)
    count = 0

    For tooth = 0 To g.Teeth - 1
        centerAngle = tooth * pitch
        AppendPolar xy, count, g.RootR, centerAngle - g.StartAngle
        If radial = 1 Then AppendPolar xy, count, g.baseR, centerAngle - g.StartAngle

        For j = 1 To nFlank
            t = g.TStart + (g.TTip - g.TStart) * j / nFlank
            radius = g.baseR * Sqr(1# + t * t)
            AppendPolar xy, count, radius, centerAngle - ToothHalfAngle(g, t)
        Next j

        For j = 1 To nTip
            theta = centerAngle - g.TipAngle + 2# * g.TipAngle * j / nTip
            AppendPolar xy, count, g.TipR, theta
        Next j

        For j = 1 To nFlank
            t = g.TTip - (g.TTip - g.TStart) * j / nFlank
            radius = g.baseR * Sqr(1# + t * t)
            AppendPolar xy, count, radius, centerAngle + ToothHalfAngle(g, t)
        Next j
        If radial = 1 Then AppendPolar xy, count, g.RootR, centerAngle + g.StartAngle

        For j = 1 To nRoot - 1
            theta = centerAngle + g.StartAngle + rootArc * j / nRoot
            AppendPolar xy, count, g.RootR, theta
        Next j
    Next tooth
    If count <> capacity Then Fail "Unexpected outline count."
    VerifyOutline xy, count
End Sub

Private Sub AppendPolar(ByRef xy() As Double, ByRef count As Long, _
                        ByVal radius As Double, ByVal angle As Double)
    xy(0, count) = radius * Cos(angle)
    xy(1, count) = radius * Sin(angle)
    count = count + 1
End Sub

Private Sub CheckWorm(ByVal fields As Variant)
    Dim starts As Long, wheelZ As Long, hand As Long, driver As Long
    Dim mx As Double, q As Double, alphaX As Double, alphaN As Double
    Dim nIn As Double, torque As Double, fEff As Double, ambient As Double
    Dim ua As Double, limitC As Double, w1 As Double, w2 As Double
    Dim d1 As Double, d2 As Double, gamma As Double, tanG As Double
    Dim lead As Double, efficiency As Double, forward As Double, reverse As Double
    Dim n1 As Double, n2 As Double, vSlide As Double, pIn As Double, loss As Double
    Dim ft1 As Double, ft2 As Double, fr As Double, fx As Double, fz As Double
    Dim tanAlphaN As Double, iRatio As Double


    starts = IntegerField(fields, 0, 1, 12)
    wheelZ = IntegerField(fields, 1, 3, 1000)
    mx = Num(fields, 2)
    q = Num(fields, 3)
    alphaX = Num(fields, 4)
    hand = IntegerField(fields, 5, -1, 1)
    nIn = Num(fields, 6)
    torque = Num(fields, 7)
    driver = IntegerField(fields, 8, 1, 2)
    fEff = Num(fields, 9)
    ambient = Num(fields, 10)
    ua = Num(fields, 11)
    limitC = Num(fields, 12)
    w1 = Num(fields, 13)
    w2 = Num(fields, 14)

    If hand = 0 Then Fail "Use hand +1 or -1."
    If mx <= 0# Or q <= 2.5 Or alphaX <= 0# Or alphaX >= 45# Or _
       w1 <= 0# Or w2 <= 0# Then
        Fail "Require mx > 0, q > 2.5, 0 < axial alpha < 45 deg, and positive widths."
    End If
    If fEff < 0# Or torque < 0# Or ua < 0# Then
        Fail "Friction, torque magnitude, and UA must be nonnegative."
    End If
    If ua > 0# And limitC <= ambient Then Fail "Oil limit must exceed ambient."
    If torque > 0# And nIn = 0# Then Fail "Use a nonzero signed speed for running loads."

    iRatio = CDbl(wheelZ) / starts
    d1 = q * mx
    d2 = wheelZ * mx
    lead = PI * mx * starts
    tanG = starts / q
    gamma = Atn(tanG)
    tanAlphaN = Tan(alphaX * PI / 180#) * Cos(gamma)
    alphaN = Atn(tanAlphaN)
    forward = tanG * (1# - tanG * fEff) / (tanG + fEff)
    If forward <= 0# Then Fail "Chosen lead angle and friction are outside the model."
    If tanG > fEff Then reverse = (tanG - fEff) / (tanG * (1# + tanG * fEff))

    Emit String$(64, "=")
    Emit "CYLINDRICAL ZA WORM | 90 deg | nominal unshifted geometry"
    Emit "Starts/wheel teeth=" & starts & "/" & wheelZ & "  hand=" & hand
    Emit "Ratio magnitude z2/z1=" & F(iRatio)
    Emit "Pitch d1/d2 and center [mm]=" & F(d1) & " / " & _
                F(d2) & " / " & F((d1 + d2) / 2#)
    Emit "Axial pitch / lead [mm]=" & F(PI * mx) & " / " & F(lead)
    Emit "Normal module [mm]=" & F(mx * Cos(gamma))
    Emit "Lead angle / normal pressure angle [deg]=" & _
                F(gamma * 180# / PI) & " / " & F(alphaN * 180# / PI)
    Emit "Worm tip/root diameter [mm]=" & F(d1 + 2# * mx) & " / " & F(d1 - 2.5 * mx)
    Emit "Wheel central-plane tip/root [mm]=" & _
                F(d2 + 2# * mx) & " / " & F(d2 - 2.5 * mx)
    Emit "Input widths [mm]=" & F(w1) & " / " & F(w2)
    Emit "Worm-driving mesh efficiency=" & F(forward)
    If reverse > 0# Then
        Emit "Wheel-driving mesh efficiency=" & F(reverse)
    Else
        Emit "Wheel drive blocked by the assumed friction model."
        Emit "This does not establish a holding or braking capacity."
    End If
    Emit "Effective friction angle [deg]=" & F(Atn(fEff) * 180# / PI)
    Emit "Lead minus friction angle [deg]=" & F((gamma - Atn(fEff)) * 180# / PI)
    Emit "Rating and worm-wheel flank generation unavailable in this module."

    If driver = 2 And reverse <= 0# Then
        Exit Sub
    End If

    If driver = 1 Then
        efficiency = forward
        n1 = nIn
        n2 = -hand * n1 / iRatio
    Else
        efficiency = reverse
        n2 = nIn
        n1 = -hand * n2 * iRatio
    End If
    vSlide = PI * d1 * Abs(n1) / (60000# * Cos(gamma))
    Emit "Driver=" & driver & "  n1/n2 [rpm]=" & F(n1) & " / " & F(n2)
    Emit "Reference sliding speed [m/s]=" & F(vSlide)

    If nIn <> 0# And torque > 0# Then
        pIn = Abs(nIn) * 2# * PI / 60# * torque
        loss = pIn * (1# - efficiency)
        If driver = 1 Then
            ft1 = 2000# * torque / d1
            ft2 = 2000# * torque * iRatio * efficiency / d2
            fr = ft1 * tanAlphaN / (Sin(gamma) + fEff * Cos(gamma))
            fx = -Sgn(n2) * ft2
            fz = -Sgn(n1) * ft1
        Else
            ft2 = 2000# * torque / d2
            ft1 = 2000# * torque * efficiency / (iRatio * d1)
            fr = ft2 * tanAlphaN / (Cos(gamma) + fEff * Sin(gamma))
            fx = Sgn(n2) * ft2
            fz = Sgn(n1) * ft1
        End If

        Emit "Input/output/lost power [W]=" & F(pIn) & " / " & _
                    F(pIn * efficiency) & " / " & F(loss)
        Emit "Output torque magnitude [N m]=" & _
                    F(pIn * efficiency / (2# * PI * Abs(n2 * (2 - driver) + _
                    n1 * (driver - 1)) / 60#))
        Emit "Worm axis +X; wheel axis +Z; wheel center on +Y."
        Emit "Worm force XYZ [N]=" & F(fx) & ", " & F(-fr) & ", " & F(fz)
        Emit "Wheel force XYZ [N]=" & F(-fx) & ", " & F(fr) & ", " & F(-fz)

        If ua > 0# Then
            Emit "Thermal estimate uses mesh loss, constant UA, no parasitic loss."
            Emit "Equilibrium oil temperature [C]=" & F(ambient + loss / ua)
            Emit "Heat rejection at limit [W]=" & F(ua * (limitC - ambient))
            Emit "Minimum UA at limit [W/K]=" & F(loss / (limitC - ambient))
            If loss > ua * (limitC - ambient) Then Emit "WARNING: predicted oil temperature exceeds limit."
            Emit "Heat margin at limit [W]=" & F(ua * (limitC - ambient) - loss)
        End If
    End If
End Sub



Private Sub Emit(ByVal message As String)
    reportText = reportText & message & vbCrLf
    Debug.Print message
End Sub

Private Sub ReadBlank(ByRef mesh As SpurMesh, ByVal fields As Variant)
    mesh.G1.Width = Num(fields, 0)
    mesh.G2.Width = Num(fields, 1)
    mesh.G1.Bore = Num(fields, 2)
    mesh.G2.Bore = Num(fields, 3)
    mesh.Backlash = Num(fields, 4)
    If mesh.G1.Width <= 0# Or mesh.G2.Width <= 0# Then Fail "Face widths must be positive."
    If mesh.G1.Bore < 0# Or mesh.G2.Bore < 0# Or mesh.Backlash < 0# Then
        Fail "Bores and backlash must be nonnegative."
    End If
End Sub

Private Sub ReadSpur(ByRef mesh As SpurMesh, ByVal g As Variant, ByVal blanks As Variant)
    Dim issue As String
    ReadBlank mesh, blanks
    mesh.G1.Teeth = IntegerField(g, 0, 3, MAX_TEETH)
    mesh.G2.Teeth = IntegerField(g, 1, 3, MAX_TEETH)
    mesh.ModMM = Num(g, 2)
    mesh.AlphaDeg = Num(g, 3)
    issue = ValidateSpur(mesh)
    If Len(issue) > 0 Then Fail issue
End Sub

Public Function SpurReport(ByVal g As Variant, ByVal blanks As Variant, _
                           ByVal loads As Variant) As String
    Dim mesh As SpurMesh
    ReadSpur mesh, g, blanks
    reportText = vbNullString
    PrintSpur mesh, Num(loads, 0), Num(loads, 1), Num(loads, 2), IntegerField(loads, 3, 1, 2)
    SpurReport = reportText
End Function

Public Function WormReport(ByVal fields As Variant) As String
    reportText = vbNullString
    CheckWorm fields
    WormReport = reportText
End Function

Public Sub GenerateSpur(ByVal g As Variant, ByVal blanks As Variant, ByVal teeth As Boolean)
    Dim mesh As SpurMesh, number As Long, details As String
    On Error GoTo Failed
    stage = "Validating spur geometry"
    ReadSpur mesh, g, blanks
    MakeAssembly mesh, teeth
    Exit Sub
Failed:
    number = Err.Number
    details = stage & " [" & number & "] " & Err.Description
    Debug.Print details
    Err.Raise number, "GenerateSpur", details
End Sub

' Geometry of the ideal line of action, independent of drive direction.
Private Function CommonTeeth(ByVal a As Long, ByVal b As Long) As Long
    Dim remainder As Long
    Do While b > 0
        remainder = a Mod b
        a = b
        b = remainder
    Loop
    CommonTeeth = a
End Function

Private Sub MeshDiagnostics(ByRef mesh As SpurMesh, ByVal rpm1 As Double, ByVal rpm2 As Double)
    Dim a As Double, path1 As Double, path2 As Double, common As Long
    Dim width As Double, pairPeriod As Long, pb As Double, hz As Double
    a = mesh.AlphaDeg * PI / 180#
    pb = PI * mesh.modMM * Cos(a)
    path1 = mesh.G1.baseR * mesh.G1.TTip - mesh.G1.PitchR * Sin(a)
    path2 = mesh.G2.baseR * mesh.G2.TTip - mesh.G2.PitchR * Sin(a)
    common = CommonTeeth(mesh.G1.Teeth, mesh.G2.Teeth)
    pairPeriod = (mesh.G1.Teeth \ common) * mesh.G2.Teeth
    width = MinD(mesh.G1.Width, mesh.G2.Width)
    Emit "CONTACT AND TOOTH REPEAT"
    Emit "Base pitch [mm]=" & F(pb)
    Emit "Pitch point to tip G1/G2 along action line [mm]=" & F(path1) & " / " & F(path2)
    Emit "Active path [mm]=" & F(path1 + path2)
    Emit "Nominal face overlap [mm]=" & F(width)
    Emit "Root to bore wall G1/G2 [mm]=" & F(mesh.G1.RootR - mesh.G1.Bore / 2#) & " / " & F(mesh.G2.RootR - mesh.G2.Bore / 2#)
    If MinD(mesh.G1.RootR - mesh.G1.Bore / 2#, mesh.G2.RootR - mesh.G2.Bore / 2#) < mesh.modMM Then Emit "Review thin rim: wall below one module."
    Emit "Common divisor=" & common & "  Tooth pair repeats after " & pairPeriod & " engagements."
    Emit "Distinct mates per tooth G1/G2=" & (mesh.G2.Teeth \ common) & " / " & (mesh.G1.Teeth \ common)
    If common = 1 Then Emit "Hunting tooth pair: every tooth meets every opposite tooth."
    If rpm1 <> 0# Then
        hz = Abs(rpm1) * mesh.G1.Teeth / 60#
        Emit "Mesh frequency [Hz]=" & F(hz)
        Emit "Tooth pair repeat [s]=" & F(pairPeriod / hz)
        Emit "Pitch velocity [m/s]=" & F(2# * PI * mesh.G1.PitchR * Abs(rpm1) / 60000#)
        Emit "Peak sliding speed [m/s]=" & F(MaxD(path1, path2) * (Abs(rpm1) + Abs(rpm2)) * 2# * PI / 60000#)
    End If
End Sub

Private Sub VerifyOutline(ByRef xy() As Double, ByVal count As Long)
    Dim i As Long, j As Long, dx As Double, dy As Double
    For i = 0 To count - 1
        j = (i + 1) Mod count
        dx = xy(0, j) - xy(0, i)
        dy = xy(1, j) - xy(1, i)
        If dx * dx + dy * dy < 0.000001 Then Fail "Edge under 0.001 mm. Use envelope mode or revise dimensions."
        If xy(0, i) * xy(1, j) - xy(1, i) * xy(0, j) < -0.0000001 Then Fail "Profile angular order failed."
    Next i
End Sub

Private Function DecimalDXF(ByVal x As Double) As String
    DecimalDXF = Replace(Format$(x, "0.000000000"), ",", ".")
End Function

Private Sub WriteProfile(ByVal stream As Object, ByRef g As SpurGear, ByRef xy() As Double, ByVal count As Long)
    Dim i As Long
    stream.WriteLine "0" & vbCrLf & "SECTION" & vbCrLf & "2" & vbCrLf & "ENTITIES"
    stream.WriteLine "0" & vbCrLf & "POLYLINE" & vbCrLf & "8" & vbCrLf & "0"
    stream.WriteLine "66" & vbCrLf & "1" & vbCrLf & "70" & vbCrLf & "1"
    For i = 0 To count - 1
        stream.WriteLine "0" & vbCrLf & "VERTEX" & vbCrLf & "8" & vbCrLf & "0"
        stream.WriteLine "10" & vbCrLf & DecimalDXF(xy(0, i))
        stream.WriteLine "20" & vbCrLf & DecimalDXF(xy(1, i))
        stream.WriteLine "30" & vbCrLf & "0"
    Next i
    stream.WriteLine "0" & vbCrLf & "SEQEND" & vbCrLf & "8" & vbCrLf & "0"
    If g.Bore > 0# Then
        stream.WriteLine "0" & vbCrLf & "CIRCLE" & vbCrLf & "8" & vbCrLf & "0"
        stream.WriteLine "10" & vbCrLf & "0" & vbCrLf & "20" & vbCrLf & "0" & vbCrLf & "30" & vbCrLf & "0"
        stream.WriteLine "40" & vbCrLf & DecimalDXF(g.Bore / 2#)
    End If
    stream.WriteLine "0" & vbCrLf & "ENDSEC" & vbCrLf & "0" & vbCrLf & "EOF"
    stream.Close
End Sub

Public Function ExportStudio(ByVal parent As String, ByVal summary As String, ByVal geometry As Variant, ByVal blanks As Variant) As String
    Dim fs As Object, folder As String, stream As Object, mesh As SpurMesh
    Dim x1() As Double, x2() As Double, n1 As Long, n2 As Long
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not fs.FolderExists(parent) Then Fail "Choose an existing folder."
    If IsArray(geometry) Then
        ReadSpur mesh, geometry, blanks
        SpurOutline mesh.G1, x1, n1
        SpurOutline mesh.G2, x2, n2
    End If
    folder = fs.BuildPath(parent, "GearStudio_" & Format$(Now, "yyyymmdd_hhnnss"))
    If fs.FolderExists(folder) Then Fail "Export folder already exists. Retry in a second."
    fs.CreateFolder folder
    Set stream = fs.CreateTextFile(fs.BuildPath(folder, "Calculation.txt"), False, True)
    stream.WriteLine summary
    stream.Close
    If IsArray(geometry) Then
        WriteProfile fs.CreateTextFile(fs.BuildPath(folder, "Gear1_mm.dxf"), False), mesh.G1, x1, n1
        WriteProfile fs.CreateTextFile(fs.BuildPath(folder, "Gear2_mm.dxf"), False), mesh.G2, x2, n2
    End If
    ExportStudio = folder
End Function

Private Sub Require(ByVal condition As Boolean, ByVal label As String)
    If Not condition Then Fail "Self-test failed: " & label
End Sub

Public Sub GearStudioSelfTest()
    Dim mesh As SpurMesh, g As Variant, b As Variant, r As String, rows As Collection
    Dim xy() As Double, n As Long, z As Long
    g = Split("20;40;2;20", ";")
    b = Split("20;18;10;12;0.08", ";")
    ReadSpur mesh, g, b
    Require Abs(mesh.center - 60#) < 0.0000001, "center"
    Require Abs(mesh.ContactRatio - 1.63519) < 0.00001, "contact ratio"
    Require CommonTeeth(19, 41) = 1 And CommonTeeth(20, 40) = 20, "hunting pair"
    r = SpurReport(g, b, Split("1200;30;0;1", ";"))
    Require InStr(r, "Mesh frequency [Hz]=" & F(400)) > 0, "frequency"
    Require InStr(r, F(-1500)) > 0, "force"
    Require InStr(r, "Tooth pair repeat [s]=" & F(0.1)) > 0, "period"
    r = SpurReport(g, b, Split("-600;0;" & "3.7699111843" & ";2", ";"))
    Require InStr(r, F(30) & " / " & F(60)) > 0, "reverse drive power"
    Set rows = SearchGears(Split("60;2;2;1;18;100;0;20", ";"), b)
    Require rows.Count > 0, "design search"
    g = rows(1)
    Require g(0) = 20 And g(1) = 40, "search rank"
    For z = 18 To 120
        ReadSpur mesh, Array(CStr(z), "40", "2", "20"), b
        SpurOutline mesh.G1, xy, n
        Require n Mod z = 0, "periodic outline"
    Next z
    mesh.G1.Teeth = 17
    Require Len(ValidateSpur(mesh)) > 0, "undercut rejection"
    r = WormReport(Split("2;40;4;10;20;1;1200;10;1;0.05;25;8;80;40;20", ";"))
    Require InStr(r, "Worm-driving mesh efficiency=" & F(0.792)) > 0, "worm efficiency"
    MsgBox "Gear Studio 3 passed. Checked 103 profiles, loads, search, contact, undercut and worm efficiency.", vbInformation
End Sub
