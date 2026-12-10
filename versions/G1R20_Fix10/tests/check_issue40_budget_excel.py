"""Execute the production HSD budget procedures in Excel with a deterministic clock."""
import json
from pathlib import Path
import re

import pythoncom
import win32com.client

ROOT = Path(__file__).resolve().parents[1]

MOCKS = '''Option Explicit
Private TestNow As Double, TestRemaining As Double, TestGrace As Double
Private Const Reserve As Double = 600#
Private RPX_ThinChainBudgetActive As Boolean
Private XStatus As String, XIteration As Long
Private hTau As Double, XPrimalResidual As Double, XDualResidual As Double
Private Function RPX_DiagClock() As Double
 RPX_DiagClock = TestNow
End Function
Private Function RPX_ThinSolveSeconds(ByVal seconds As Double) As Double
 Dim available As Double
 RPX_ThinSolveSeconds = seconds
 available = TestRemaining - Reserve
 If available < 0# Then available = 0#
 If seconds > available Then RPX_ThinSolveSeconds = available
End Function
Private Function RPX_ThinRemainingSeconds(ByRef source As String) As Double
 source = "fake_clock": RPX_ThinRemainingSeconds = TestRemaining
End Function
Private Function RPX_ThinUpperProtectOn() As Boolean
 RPX_ThinUpperProtectOn = False
End Function
Private Sub RPX_ThinUpperProtectCheck(ByVal purpose As String)
End Sub
Private Function RPX_SchurFinite(ByVal value As Double) As Boolean
 RPX_SchurFinite = True
End Function
Private Function RPX_Setting(ByVal key As String, ByVal fallback As Variant) As Variant
 RPX_Setting = TestGrace
End Function
Private Sub RPX_DiagEvent(ByVal name As String, ByVal detail As String)
End Sub
Public Function TestClamp(ByVal elapsed As Double, ByVal budget As Double, ByVal wall As Double, ByVal available As Double, ByVal direct As Boolean) As Variant
 TestNow = elapsed: TestRemaining = Reserve + available: RPX_ThinChainBudgetActive = True
 If direct Then
  HsdClampRemaining elapsed, available, budget, wall
 Else
  ThinHsdBudgetClamp 0#, budget, wall
 End If
 TestClamp = Array(budget, wall)
End Function
Public Function TestExpired(ByVal elapsed As Double, ByVal budget As Double, ByVal wall As Double, ByVal grace As Double, ByVal endgame As Boolean) As Boolean
 On Error GoTo Expired
 TestNow = elapsed: TestGrace = grace: RPX_ThinChainBudgetActive = True
 TestRemaining = Reserve + wall - elapsed
 If wall < 0# Then TestRemaining = 100000#
 hTau = 1#: XPrimalResidual = 1#: XDualResidual = 1#
 If endgame Then XPrimalResidual = 0#: XDualResidual = 0#
 BudgetCheck 0#, budget, 0#, 0#, wall
 TestExpired = False
 Exit Function
Expired:
 If InStr(Err.Description, "HSD_SOLVE_BUDGET_EXCEEDED") = 0 Then Err.Raise Err.Number, Err.Source, Err.Description
 TestExpired = True
End Function
'''


def main():
    source = (ROOT / 'src/vba/RPX_Solve.bas').read_text(encoding='utf-8-sig')
    procedures = []
    for name in ['HsdClampRemaining', 'ThinHsdBudgetClamp', 'ThinHsdWallCheck', 'BudgetCheck']:
        match = re.search(r'^Private Sub ' + name + r'\b.*?^End Sub', source, re.M | re.S)
        assert match, name
        procedures.append(match.group())
    # Guard all production call sites, including side floors and upper protection.
    assert source.count('Call HsdClampRemaining(') == 4
    assert 'solveBudget = RPX_ThinSolveSeconds(solveBudget)' not in source
    assert 'If solveBudget > upperAvailable' not in source
    assert 'If solveBudget > lowerAvailable' not in source
    assert 'If solveBudget > protectedWallSeconds' not in source
    assert source.count('solveStarted = RPX_DiagClock()') == 1

    # Avoid a dependency on persistent generated COM wrappers.
    win32com.client.gencache.GetClassForCLSID = lambda _: None
    app = win32com.client.DispatchEx('Excel.Application')
    app.Visible = False
    app.DisplayAlerts = False
    app.EnableEvents = False
    count = 0
    try:
        wb = app.Workbooks.Add()
        comp = wb.VBProject.VBComponents.Add(1)
        comp.Name = 'Issue40ClockQA'
        comp.CodeModule.AddFromString(MOCKS + '\n' + '\n'.join(procedures))
        macro = "'" + wb.Name + "'!"

        def clamp(elapsed, budget, wall, available, direct=False):
            nonlocal count
            result = tuple(app.Run(macro + 'TestClamp', elapsed, budget, wall, available, direct))
            count += 1
            return result

        def expired(elapsed, budget, wall, grace=0., endgame=False):
            nonlocal count
            result = bool(app.Run(macro + 'TestExpired', elapsed, budget, wall, grace, endgame))
            count += 1
            return result

        for compile_s in [0., 20., 60.]:
            initial_budget, wall = clamp(0., 120., -1., 100.)
            assert (initial_budget, wall) == (100., 100.)
            for floor in [initial_budget, 1200., 1800.]:
                # Common/recovery path and upper/lower/protection remaining clamps.
                for direct in [False, True]:
                    budget, deadline = clamp(compile_s, floor, wall, 100. - compile_s, direct)
                    assert (budget, deadline) == (100., 100.), (compile_s, floor, direct, budget, deadline)
                    assert not expired(compile_s, budget, deadline)
                    # Re-clamping the SAME total budget never adds elapsed a second time.
                    assert clamp(compile_s + 5., budget, deadline, 95. - compile_s, direct) == (100., 100.)
                    for grace in [0., .5, 2.]:
                        assert not expired(99., budget, deadline, grace, True)
                        assert expired(100.01, budget, deadline, grace, True)
            # No remaining-time clamp: preserve the ordinary solve-clock budget.
            assert clamp(compile_s, 120., -1., 5000. - compile_s)[0] == 120.
            assert clamp(compile_s, 1200., -1., 5000. - compile_s)[0] == 1200.
        # Recovery keeps its smaller total budget, while grace shares the hard wall.
        budget, wall = clamp(20., 30., 100., 80.)
        assert budget == 30. and wall == 100.
        assert not expired(29., budget, wall)
        assert expired(31., budget, wall)
        assert not expired(31., budget, wall, .5, True)
        assert expired(101., budget, wall, 2., True)
        wb.Close(False)
    finally:
        app.Quit()
    report = dict(status='PASS', actual_vba_calls=count, source='src/vba/RPX_Solve.bas',
                  scope='deterministic-clock production budget procedures; no FEM solve or performance benchmark')
    print(json.dumps(report, indent=2))


if __name__ == '__main__':
    main()
