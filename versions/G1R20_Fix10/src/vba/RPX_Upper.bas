Attribute VB_Name = "RPX_Upper"
Option Explicit
' version=20260926_0630 engine=20260926_edge_reduce
Public RWork As Object, RWork0 As Object
Private zeroPhiCosts As Collection
Private Sub AddWork(ByVal id As Long, ByVal load0 As Double, ByVal load1 As Double)
    RPX_Add RWork, id, load1 / RStressScale: RPX_Add RWork0, id, load0 / RStressScale
    RPX_CostAdd id, -load0 / RStressScale
End Sub
Public Function RPX_RigidVelocity(ByVal rigidId As Long, ByVal px As Double, ByVal py As Double, ByVal component As Long) As Object
    Dim row As Object, start As Long
    start = 12 * re + 3 * rigidId: Set row = RPX_Unit(start + component)
    If component = 0 Then RPX_Add row, start + 2, -(py - RRigids(rigidId).center(1)) Else RPX_Add row, start + 2, px - RRigids(rigidId).center(0)
    Set RPX_RigidVelocity = row
End Function
Public Sub RPX_VelocityPosition(ByVal e As Long, ByVal k As Long, ByRef px As Double, ByRef py As Double)
    Dim a As Long, b As Long
    If k < 3 Then
        px = RXY(RTri(e, k), 0): py = RXY(RTri(e, k), 1)
    Else
        a = RTri(e, k - 3): b = RTri(e, (k - 2) Mod 3)
        px = (RXY(a, 0) + RXY(b, 0)) / 2#: py = (RXY(a, 1) + RXY(b, 1)) / 2#
    End If
End Sub
Private Sub StrainRows(ByVal e As Long, ByRef bary() As Double, ByRef trace As Object, ByRef dev As Object, ByRef shear As Object)
    Dim g(0 To 5, 0 To 1) As Double, k As Long, id As Long
    RPX_P2Grad e, bary, g
    Set trace = RPX_Row(): Set dev = RPX_Row(): Set shear = RPX_Row()
    For k = 0 To 5
        id = 12 * e + 2 * k
        RPX_Add trace, id, g(k, 0): RPX_Add trace, id + 1, g(k, 1)
        RPX_Add dev, id, g(k, 0): RPX_Add dev, id + 1, -g(k, 1)
        RPX_Add shear, id, g(k, 1): RPX_Add shear, id + 1, g(k, 0)
    Next k
End Sub
Private Function TraceRow(ByRef rows() As Object, ByVal s As Double) As Object
    Dim w(0 To 2) As Double, k As Long
    RPX_TraceWeights s, w: Set TraceRow = RPX_Row()
    For k = 0 To 2: RPX_Axpy TraceRow, rows(k), w(k): Next k
End Function
Private Function BernsteinRow(ByRef rows() As Object, ByVal a As Double, ByVal b As Double, ByVal k As Long) As Object
    If k = 0 Then
        Set BernsteinRow = TraceRow(rows, a)
    ElseIf k = 2 Then
        Set BernsteinRow = TraceRow(rows, b)
    Else
        Set BernsteinRow = RPX_Row()
        RPX_Axpy BernsteinRow, TraceRow(rows, (a + b) / 2#), 2#
        RPX_Axpy BernsteinRow, TraceRow(rows, a), -0.5: RPX_Axpy BernsteinRow, TraceRow(rows, b), -0.5
    End If
End Function
Public Sub RPX_AssembleUpper()
    Dim sinPhi As Double, cosPhi As Double, tanPhi As Double
    Dim e As Long, f As Long, k As Long, j As Long, q As Long, i As Long, id As Long, rid As Long, n As Long, m As Long, rho As Long
    Dim c As Double, phi As Double, bary(0 To 2) As Double, px As Double, py As Double, weight As Double
    Dim trace As Object, dev As Object, shear As Object, row As Object, dxr As Object, dyr As Object
    Dim jt(0 To 2) As Object, jn(0 To 2) As Object, tang As Object, normal As Object, bond As Boolean
    Dim wa() As Double, aa As Double, bb As Double, multiplier As Double, kind As String
    Dim bw() As Double, w0(0 To 2) As Double, w1(0 To 2) As Double, wM(0 To 2) As Double
    Dim directIds(0 To 12) As Long, directCoef(0 To 12) As Double, component As Long, sign As Long, index As Long, direction As Double, side As Long
    Dim edgeBefore As Long, edgeAfter As Long
    Dim g(0 To 5, 0 To 1) As Double, a0(0 To 11) As Double, a1(0 To 11) As Double, a2(0 To 11) As Double
    Dim used12(0 To 11) As Boolean, cIds(0 To 12) As Long, cc0(0 To 12) As Double, cc1(0 To 12) As Double, cc2(0 To 12) As Double
    Dim eqIds(0 To 11) As Long, eqVals(0 To 11) As Double, cCnt As Long, invSin As Double, costFac As Double, baseId As Long, v0 As Double, v1 As Double
    Dim bIds(0 To 3) As Long, bVals(0 To 3) As Double
    RPX_Begin 12 * re + 3 * RR: Set RWork = RPX_Row(): Set RWork0 = RPX_Row(): Set zeroPhiCosts = New Collection: n = RSubdivisions
    If n < 1 Or n > 16 Then err.Raise 5, , "INVALID_QUADRATURE_SUBDIVISIONS"
    ReDim wa(0 To n, 0 To n)
    ReDim bw(0 To n - 1, 0 To 2, 0 To 2)
    For q = 0 To n - 1
        RPX_TraceWeights q / n, w0: RPX_TraceWeights (q + 1) / n, w1: RPX_TraceWeights (q + 0.5) / n, wM
        For j = 0 To 2
            bw(q, 0, j) = w0(j): bw(q, 2, j) = w1(j): bw(q, 1, j) = 2# * wM(j) - (w0(j) + w1(j)) / 2#
        Next j
    Next q
    For i = 0 To n - 1
        For j = 0 To n - i - 1
            wa(i, j) = wa(i, j) + 1#: wa(i + 1, j) = wa(i + 1, j) + 1#: wa(i, j + 1) = wa(i, j + 1) + 1#
            If i + j < n - 1 Then wa(i + 1, j) = wa(i + 1, j) + 1#: wa(i + 1, j + 1) = wa(i + 1, j + 1) + 1#: wa(i, j + 1) = wa(i, j + 1) + 1#
        Next j
    Next i
    For rid = 0 To RR - 1
        For j = 0 To 2
            id = 12 * re + 3 * rid + j
            If RRigids(rid).fixed(j) Then RPX_Equal RPX_Unit(id)
            AddWork id, RRigids(rid).load0(j), RRigids(rid).load1(j)
        Next j
    Next rid
    For e = 0 To re - 1
        If e Mod 256 = 0 Then RPX_Stage "upper elements " & e & "/" & re
        For k = 3 To 5
            For j = 0 To 1: AddWork 12 * e + 2 * k + j, RArea(e) / 3# * RBody0(e, j), RArea(e) / 3# * RBody1(e, j): Next j
        Next k
        rid = RRigidId(e)
        If rid >= 0 Then
            For k = 0 To 5
                RPX_VelocityPosition e, k, px, py
                For j = 0 To 1
                    Set row = RPX_Unit(12 * e + 2 * k + j): RPX_Axpy row, RPX_RigidVelocity(rid, px, py, j), -1#: RPX_Equal row
                Next j
            Next k
        Else
            RPX_StrengthTrig e, c, phi, sinPhi, cosPhi, tanPhi
            baseId = 12 * e
            If phi <> 0# Then invSin = 1# / sinPhi: costFac = RArea(e) * c / (3# * tanPhi)
            For k = 0 To 2
                bary(0) = 0#: bary(1) = 0#: bary(2) = 0#
                bary(k) = 1#: RPX_P2Grad e, bary, g
                If phi = 0# Then
                    For j = 0 To 5
                        eqIds(2 * j) = baseId + 2 * j: eqVals(2 * j) = g(j, 0)
                        eqIds(2 * j + 1) = baseId + 2 * j + 1: eqVals(2 * j + 1) = g(j, 1)
                    Next j
                    RPX_EqualDirect eqIds, eqVals, 12
                Else
                    ' Eliminate the local dilation epigraph analytically. This
                    ' preserves the cone and avoids thousands of noisy equalities.
                    For j = 0 To 5
                        v0 = g(j, 0): v1 = g(j, 1)
                        If Abs(v0) < 0.00000000000001 Then v0 = 0#
                        If Abs(v1) < 0.00000000000001 Then v1 = 0#
                        a1(2 * j) = v0: a1(2 * j + 1) = -v1
                        a2(2 * j) = v1: a2(2 * j + 1) = v0
                        If v0 <> 0# Then
                            RPX_CostAdd baseId + 2 * j, costFac * v0
                            v0 = v0 * invSin: If Abs(v0) < 0.00000000000001 Then v0 = 0#
                        End If
                        If v1 <> 0# Then
                            RPX_CostAdd baseId + 2 * j + 1, costFac * v1
                            v1 = v1 * invSin: If Abs(v1) < 0.00000000000001 Then v1 = 0#
                        End If
                        a0(2 * j) = v0: a0(2 * j + 1) = v1
                        used12(2 * j) = False: used12(2 * j + 1) = False
                    Next j
                    cCnt = 0
                    For j = 0 To 11
                        If a0(j) <> 0# Then
                            used12(j) = True: cIds(cCnt) = baseId + j
                            cc0(cCnt) = a0(j): cc1(cCnt) = a1(j): cc2(cCnt) = a2(j): cCnt = cCnt + 1
                        End If
                    Next j
                    For j = 0 To 11
                        If Not used12(j) And a1(j) <> 0# Then
                            used12(j) = True: cIds(cCnt) = baseId + j
                            cc0(cCnt) = 0#: cc1(cCnt) = a1(j): cc2(cCnt) = a2(j): cCnt = cCnt + 1
                        End If
                    Next j
                    For j = 0 To 11
                        If Not used12(j) And a2(j) <> 0# Then
                            used12(j) = True: cIds(cCnt) = baseId + j
                            cc0(cCnt) = 0#: cc1(cCnt) = 0#: cc2(cCnt) = a2(j): cCnt = cCnt + 1
                        End If
                    Next j
                    RPX_Cone3Direct cIds, cc0, cc1, cc2, cCnt
                    XC(XB - 1).modelKind = 1: XC(XB - 1).owner = e: XC(XB - 1).parameter1 = k
                End If
            Next k
            If phi = 0# Then
                For i = 0 To n
                    For j = 0 To n - i
                        bary(0) = 1# - (i + j) / n: bary(1) = i / n: bary(2) = j / n
                        RPX_P2Grad e, bary, g
                        rho = RPX_Variable(RArea(e) * c * wa(i, j) / (3# * n * n))
                        zeroPhiCosts.Add rho
                        cIds(0) = rho: cc0(0) = 1#: cc1(0) = 0#: cc2(0) = 0#: cCnt = 1
                        For k = 0 To 5
                            v0 = g(k, 0): v1 = g(k, 1)
                            If Abs(v0) < 0.00000000000001 Then v0 = 0#
                            If Abs(v1) < 0.00000000000001 Then v1 = 0#
                            a1(2 * k) = v0: a1(2 * k + 1) = -v1
                            a2(2 * k) = v1: a2(2 * k + 1) = v0
                            used12(2 * k) = False: used12(2 * k + 1) = False
                        Next k
                        For k = 0 To 11
                            If a1(k) <> 0# Then
                                used12(k) = True: cIds(cCnt) = baseId + k
                                cc0(cCnt) = 0#: cc1(cCnt) = a1(k): cc2(cCnt) = a2(k): cCnt = cCnt + 1
                            End If
                        Next k
                        For k = 0 To 11
                            If Not used12(k) And a2(k) <> 0# Then
                                used12(k) = True: cIds(cCnt) = baseId + k
                                cc0(cCnt) = 0#: cc1(cCnt) = 0#: cc2(cCnt) = a2(k): cCnt = cCnt + 1
                            End If
                        Next k
                        RPX_Cone3Direct cIds, cc0, cc1, cc2, cCnt
                    Next j
                Next i
            End If
        End If
    Next e
    For id = 0 To RNEdge - 1
        If id Mod 512 = 0 Then RPX_Stage "upper edges " & id & "/" & RNEdge
        With REdges(id)
            e = .element(0): f = .element(1)
            If f >= 0 Then
                ' Known effective traction jump on a bonded pressure partition.
                ' Simpson is exact for affine pressure times quadratic velocity.
                If RPX_ExssasPressureOn() Then
                For k = 0 To 2
                    weight = 1#: If k = 2 Then weight = 4#
                    For j = 0 To 1
                        AddWork 12 * e + 2 * .loc(0, k) + j, .length * weight / 6# * RPX_ExssasPressureJump(id, k) * .normal(j), 0#
                    Next j
                Next k
                End If
                If RRigidId(e) < 0 Or RRigidId(e) <> RRigidId(f) Then
                    bond = (RRigidId(e) >= 0 Or RRigidId(f) >= 0 Or RMatId(e) <> RMatId(f))
                    If bond Then
                        For k = 0 To 2
                            bIds(0) = 12 * f + 2 * .loc(1, k): bVals(0) = 1#
                            bIds(1) = 12 * e + 2 * .loc(0, k): bVals(1) = -1#
                            RPX_EqualDirect bIds, bVals, 2
                            bIds(0) = bIds(0) + 1: bIds(1) = bIds(1) + 1
                            RPX_EqualDirect bIds, bVals, 2
                        Next k
                    Else
                        RPX_StrengthTrig e, c, phi, sinPhi, cosPhi, tanPhi
                        If phi <> 0# Then edgeBefore = edgeBefore + 2 * (2 * n + 1)
                        v0 = .normal(0): If Abs(v0) < 0.00000000000001 Then v0 = 0#
                        v1 = .normal(1): If Abs(v1) < 0.00000000000001 Then v1 = 0#
                        For k = 0 To 2
                            bIds(0) = 12 * f + 2 * .loc(1, k): bVals(0) = v0
                            bIds(1) = 12 * e + 2 * .loc(0, k): bVals(1) = -v0
                            bIds(2) = bIds(0) + 1: bVals(2) = v1
                            bIds(3) = bIds(1) + 1: bVals(3) = -v1
                            If phi = 0# Then
                                RPX_EqualDirect bIds, bVals, 4
                            Else
                                weight = 1#: If k = 2 Then weight = 4#
                                costFac = weight * .length * c / (6# * tanPhi)
                                For j = 0 To 3
                                    If bVals(j) <> 0# Then RPX_CostAdd bIds(j), costFac * bVals(j)
                                Next j
                            End If
                        Next k
                        For q = 0 To n - 1
                            For k = 0 To 2
                                If phi = 0# Or k = 1 Or (q = 0 And k = 0) Or (q = n - 1 And k = 2) Then
                                    If phi = 0# Then rho = RPX_Variable(.length * c / (3# * n)): zeroPhiCosts.Add rho
                                    For sign = -1 To 1 Step 2
                                        index = 0
                                        For side = 0 To 1
                                            For j = 0 To 2
                                                For component = 0 To 1
                                                    directIds(index) = 12 * .element(side) + 2 * .loc(side, j) + component
                                                    If phi = 0# Then direction = sign * .tangent(component) Else direction = .normal(component) + sign * tanPhi * .tangent(component)
                                                    directCoef(index) = (2 * side - 1) * bw(q, k, j) * direction: index = index + 1
                                                Next component
                                            Next j
                                        Next side
                                        If phi = 0# Then
                                            directIds(12) = rho: directCoef(12) = 1#: RPX_LinearDirect directIds, directCoef, 13
                                        Else
                                            RPX_LinearDirect directIds, directCoef, 12
                                            edgeAfter = edgeAfter + 1
                                            With XC(XB - 1)
                                                .modelKind = 2: .owner = id: .parameter1 = q: .parameter2 = k: .directionSign = sign
                                            End With
                                        End If
                                    Next sign
                                End If
                            Next k
                        Next q
                    End If
                End If
            Else
                kind = .kind
                For k = 0 To 2
                    weight = 1#: If k = 2 Then weight = 4#
                    m = .loc(0, k): RPX_VelocityPosition e, m, px, py
                    For j = 0 To 1
                        AddWork 12 * e + 2 * m + j, .length * weight / 6# * .load0(j), .length * weight / 6# * .load1(j)
                        If kind = "fixed" Or (kind = "roller_x" And j = 0) Or (kind = "roller_y" And j = 1) Then
                            bIds(0) = 12 * e + 2 * m + j: bVals(0) = 1#
                            RPX_EqualDirect bIds, bVals, 1
                        ElseIf kind = "rigid" Then
                            Set row = RPX_Unit(12 * e + 2 * m + j): RPX_Axpy row, RPX_RigidVelocity(.rigidId, px, py, j), -1#: RPX_Equal row
                        End If
                    Next j
                Next k
            End If
        End With
    Next id
    If RWork.count = 0 Then err.Raise 5, , "ZERO_REFERENCE_LOAD"
    RPX_Equal RWork, 1#
    RPX_DiagEvent "edge_constraint_mode", "engine=20260926_edge_reduce;ver=20260926_0630;quadrature=" & n & ";scalar_before=" & edgeBefore & ";scalar_after=" & edgeAfter
End Sub

Public Sub RPX_RefreshUpper(ByVal oldFactor As Double)
    RPX_NativeBulkReset
    Dim sinPhi As Double, cosPhi As Double, tanPhi As Double
    Dim i As Long, j As Long, e As Long, side As Long, k As Long, component As Long, q As Long, b As Long, n As Long
    Dim c As Double, phi As Double, w0(0 To 2) As Double, w1(0 To 2) As Double, wM(0 To 2) As Double
    Dim bw() As Double, direction As Double, item As Variant
    Dim bary(0 To 2) As Double, g(0 To 5, 0 To 1) As Double, invSin As Double, locIdx As Long, v As Double
    Dim nx As Double, ny As Double, tx As Double, ty As Double, d0 As Double, d1 As Double
    If zeroPhiCosts.count > 0 Then
        For Each item In zeroPhiCosts: XQ(CLng(item)) = XQ(CLng(item)) * oldFactor / RStrengthFactor: Next item
        If XOriginalCompiled.ready And Not XOriginalCompiled.affine Then
            For Each item In zeroPhiCosts
                i = CLng(item)
                XOriginalCompiled.cost(i) = XQ(i) * XQScale
            Next item
            XOriginalCompiled.normalizedCost = XQ
        End If
    End If
    If XOriginalCompiled.ready And Not XOriginalCompiled.affine Then
        XOriginalCompiled.strengthFactor = RStrengthFactor
    End If
    n = RSubdivisions
    ReDim bw(0 To n - 1, 0 To 2, 0 To 2)
    For q = 0 To n - 1
        RPX_TraceWeights q / n, w0: RPX_TraceWeights (q + 1) / n, w1: RPX_TraceWeights (q + 0.5) / n, wM
        For j = 0 To 2
            bw(q, 0, j) = w0(j): bw(q, 2, j) = w1(j): bw(q, 1, j) = 2# * wM(j) - (w0(j) + w1(j)) / 2#
        Next j
    Next q
    For i = 0 To XB - 1
        With XC(i)
            If .modelKind = 1 Then
                e = .owner
                Call RPX_StrengthTrig(e, c, phi, sinPhi, cosPhi, tanPhi)
                invSin = 1# / sinPhi
                bary(0) = 0#: bary(1) = 0#: bary(2) = 0#: bary(.parameter1) = 1#
                RPX_P2Grad e, bary, g
                For j = 0 To .count - 1
                    locIdx = .ids(j) - 12 * e
                    v = g(locIdx \ 2, locIdx Mod 2)
                    If Abs(v) < 0.00000000000001 Then
                        .coef(0, j) = 0#
                    Else
                        v = v * invSin
                        If Abs(v) < 0.00000000000001 Then .coef(0, j) = 0# Else .coef(0, j) = v
                    End If
                Next j
            ElseIf .modelKind = 2 Then
                e = REdges(.owner).element(0): RPX_StrengthTrig e, c, phi, sinPhi, cosPhi, tanPhi: q = .parameter1: b = .parameter2
                nx = REdges(.owner).normal(0): ny = REdges(.owner).normal(1)
                tx = REdges(.owner).tangent(0): ty = REdges(.owner).tangent(1)
                d0 = nx + .directionSign * tanPhi * tx: d1 = ny + .directionSign * tanPhi * ty
                For j = 0 To .count - 1
                    side = j \ 6: k = (j Mod 6) \ 2: component = j Mod 2
                    If component = 0 Then direction = d0 Else direction = d1
                    .coef(0, j) = (2 * side - 1) * bw(q, b, k) * direction
                Next j
            End If
        End With
    Next i
End Sub
