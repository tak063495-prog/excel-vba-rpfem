"""Exercise the production thin-layer trial selector and rejection path in Excel."""
from pathlib import Path

import win32com.client

SOURCE = Path(__file__).resolve().parents[1] / "src/vba/RPX_Fs.bas"

HARNESS = """Option Explicit
Private calls As Long, signed As Boolean, point As Double, dualPoint As Double
Private Sub RPX_AccuracyUpperDualFirstArm(ByVal x As Double)
    dualPoint = x
End Sub
Private Sub RPX_AccuracyUpperDualFirstReset()
End Sub
Private Function TryNativeFsValue(ByVal x As Double, ByVal mode As String, ByVal target As Double, ByRef fx As Double) As Boolean
    calls = calls + 1: point = x: fx = 99#
    TryNativeFsValue = signed
End Function
Private Sub RPX_DiagEvent(ByVal key As String, ByVal detail As String)
End Sub
Public Function Probe(ByVal i As Long, ByVal expansionCount As Long, ByVal accept As Boolean, ByVal sampleA As Double, ByVal sampleB As Double, ByVal davisGrid As Boolean, ByVal re As Long, ByVal limitActive As Boolean) As Variant
    Dim gridExpanded As Boolean, gridStart As Long, unknownTrial As Double, XStatus As String, thinFsPolicy As String
    If davisGrid Then thinFsPolicy = "DAVIS_EQUIVALENT"
    dualPoint = 0#: XStatus = "NATIVE_SIGN_UNKNOWN"
    Dim a As Double, b As Double, x As Double, gridA As Double, gridB As Double, trialFs As Double
    Dim width As Double, fx As Double, mode As String, target As Double, RFsTolerance As Double, valueScale As Double, nativeSigned As Boolean
    mode = "upper": target = 0.999999: RFsTolerance = 0.0001: valueScale = 1#
    a = 0.75: b = 0.762: width = b - a: x = (a + b) / 2#: gridA = a: gridB = b
    calls = 0: point = 0#: signed = accept
{schedule}
    Probe = Array(False, calls, x, point, a, b, gridExpanded, dualPoint, unknownTrial)
    Exit Function
ApplySignedPoint:
    Probe = Array(True, calls, x, point, a, b, gridExpanded, dualPoint, unknownTrial)
End Function
Public Function Sample(ByVal mode As String, ByVal primalRole As String, ByVal primalStatus As Long, ByVal accepted As Boolean, ByVal primalAuditPass As Boolean, ByVal RPX_ThinChainBudgetActive As Boolean, Optional ByVal fixedLoadSample As Double = 0#) As Double
    Dim objective As Double: objective = -1.01
    Dim primalSample As Double, primalObjective As Double
    If mode = "lower" Then primalObjective = -1.01 Else primalObjective = 1.01
{sample}
    Sample = primalSample
End Function
Private Function RPX_SchurFinite(ByVal value As Double) As Boolean
    RPX_SchurFinite = True
End Function
"""


def grid(a, b, depth):
    points = [a, b]
    for _ in range(depth):
        points = [x for l, r in zip(points, points[1:]) for x in (l, (l + r) / 2)] + [b]
    return points


def main():
    source = SOURCE.read_text(encoding="utf8")
    start = source.index("Private Function ThinGridTrial(")
    selector = source[start:source.index("End Function", start) + len("End Function")]
    start = source.index("                If davisGrid And expansionCount")
    schedule = source[start:source.index("                ' Try nearby native-only", start)]
    native = SOURCE.with_name("RPX_AccuracyNative.bas").read_text(encoding="utf8")
    start = native.index("    If RPX_ThinChainBudgetActive And accepted And primalAuditPass")
    sample = native[start:native.index("    RPX_AccuracyDirectBound = accepted", start)]
    code = HARNESS.format(schedule=schedule, sample=sample) + selector.replace("Private Function", "Public Function")
    win32com.client.gencache.GetClassForCLSID = lambda _: None
    app = win32com.client.DispatchEx("Excel.Application")
    app.Visible = app.DisplayAlerts = app.EnableEvents = False
    try:
        book = app.Workbooks.Add()
        book.VBProject.VBComponents.Add(1).CodeModule.AddFromString(code)
        select = f"'{book.Name}'!ThinGridTrial"
        probe = f"'{book.Name}'!Probe"
        count = 0
        for origin, target in ((0.75, 0.999999), (1.5, 1.000001)):
            scale = max(1.0, origin)
            points = grid(origin, origin + 0.012 * scale, 7)
            # A power law has a known root. The original dyadic coordinates
            # must be reproduced even after the bracket ceases to be dyadic.
            for left, right in [(0, 128), (11, 73), (81, 84)]:
                a, b = points[left], points[right]
                for root in points[left + 1:right]:
                    sa, sb = (target * (root / x) ** 2 for x in (a, b))
                    result = app.Run(select, points[0], points[-1], a, b, sa, sb, target, 0.0001 * scale)
                    assert result == root, (a, b, root, result)
                    count += 1
            for sa, sb in [(0, 0.99), (1.01, 0), (2.1, 0.99), (1.01, 0.3),
                           (0.99, 1.01), (target, 0.95), (target + 1e-10, target - 1e-10)]:
                assert app.Run(select, points[0], points[-1], points[0], points[-1],
                               sa, sb, target, 0.0001 * scale) == 0
                count += 1
        for i, expansions, accepted, expected in [(1, 0, True, 1), (3, 0, True, 1),
                                                  (1, 0, False, 1), (4, 0, True, 0), (1, 1, True, 0)]:
            used, calls, x, trial, a, b, expanded, dual, unknown = app.Run(
                probe, i, expansions, accepted, 1.02, 0.99, False, 2500, False)
            assert not expanded and not dual
            assert unknown == (trial if not accepted else 0)
            assert calls == expected and used == bool(accepted and calls)
            assert (a, b) == (0.75, 0.762)
            assert x == (trial if used else (a + b) / 2)
            if calls:
                assert a < trial < b and trial != (a + b) / 2
            count += 1
        # Rebase only after an expansion on an unrestricted Davis bracket.
        for davis, limited in [(True, False), (False, False), (True, True)]:
            used, calls, x, trial, a, b, expanded, dual, _ = app.Run(
                probe, 6, 2, True, 1.02, 0.99, davis, 2500, limited)
            assert expanded == (davis and not limited) == used == bool(calls)
            assert not dual and (a, b) == (0.75, 0.762)
            count += 1
        # A dual-first request is only a choice of solve order.
        for davis, size, iteration, right, arm in [
            (True, 2000, 3, 0.99998, True), (True, 1999, 3, 0.99998, False),
            (True, 2000, 2, 0.99998, False), (True, 2000, 3, 0.99, False),
            (False, 2000, 3, 0.99998, False),
        ]:
            used, calls, x, trial, a, b, expanded, dual, unknown = app.Run(
                probe, iteration, 0, False, 1.02, right, davis, size, False)
            assert not used and calls == 1 and x == (a + b) / 2 and unknown == trial
            assert dual == (trial if arm else 0)
            count += 1
        sample_macro = f"'{book.Name}'!Sample"
        for role in ("original_primal", "original_primal_pivot_retry", "recovered_primal", "none"):
            for status in (1, 4, 5, 9):
                for flags in [(True, True, True), (False, True, True), (True, False, True), (True, True, False)]:
                    got = app.Run(sample_macro, "upper", role, status, *flags)
                    allowed = role.startswith("original_primal") and status in (1, 4) and all(flags)
                    assert got == (1.01 if allowed else 0), (role, status, flags)
                    count += 1
        assert app.Run(sample_macro, "lower", "original_primal", 9, True, True, True) == 1.01
        count += 1
        for load, accepted in [(1.01, True), (1.0, True), (1.01, False)]:
            got = app.Run(sample_macro, "lower", "fixed_load_projection", 4, accepted, True, True, load)
            assert got == (1.01 if accepted and load == 1.01 else 0)
            count += 1
        print(f"PASS {count} thin-layer trial checks")
    finally:
        for book in list(app.Workbooks):
            book.Close(False)
        app.Quit()


if __name__ == "__main__":
    main()
