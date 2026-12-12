"""Exercise the production phi=0 acceptance path with controlled solver/audit outputs."""
from pathlib import Path

import win32com.client

SOURCE = Path(__file__).resolve().parents[1] / "src/vba/RPX_AccuracyNative.bas"
HARNESS = """Option Explicit
Private Type RPX_AccuracyProgram
    placeholder As Long
End Type
Private Type Soil
    friction As Double
End Type
Private RMaterials(0 To 0) As Soil, RMatId(0 To 0) As Long, re As Long
Private RStrengthFactor As Double, RPX_OrderMode As String, XStatus As String, XCancel As Boolean
Private AccuracyNativeSolverStatus As Long, AccuracyNativeCallId As Long, AccuracyNativeDualAuditCallId As Long
Private AccuracyNativeEquality As Double, AccuracyNativeCone As Double, AccuracyNativeDualAudited As Boolean
Private AccuracyNativeDualObjective As Double, AccuracyNativeDualStat As Double, AccuracyNativeDualCone As Double
Private xx() As Double, XObjective As Double, XGap As Double, XPrimalResidual As Double, XDualResidual As Double
Private fault As String, work As Double, commits As Long
Private Function RPX_DirectEnabled() As Boolean
    RPX_DirectEnabled = (fault <> "disabled")
End Function
Private Function RPX_Setting(key As String, ByVal fallback As Double) As Double
    RPX_Setting = fallback
End Function
Private Function RPX_SchurFinite(ByVal v As Double) As Boolean
    RPX_SchurFinite = (Abs(v) < 1E+290)
End Function
Private Function RPX_AccuracyExport(ByVal f As Double, ByVal side As String, pr As RPX_AccuracyProgram) As Boolean
    RPX_AccuracyExport = (fault <> "export")
End Function
Private Function RPX_AccuracySolve(pr As RPX_AccuracyProgram, seconds As Double, x() As Double, y() As Double) As Boolean
    ReDim x(0): ReDim y(0): x(0) = 7#
    RPX_AccuracySolve = (fault <> "no_vector")
End Function
Private Function RPX_AccuracyPrimalAudit(pr As RPX_AccuracyProgram, x() As Double, obj As Double) As Boolean
    obj = work: RPX_AccuracyPrimalAudit = (fault <> "primal")
End Function
Private Function RPX_AccuracyDualAudit(pr As RPX_AccuracyProgram, y() As Double, ByVal role As String) As Boolean
    AccuracyNativeDualAudited = (fault <> "dual")
    RPX_AccuracyDualAudit = (AccuracyNativeDualObjective >= 1.000003)
End Function
Private Function RPX_FieldGate(ByVal side As String, x() As Double, ByVal f As Double, ByVal q As Long, obj As Double, measured As Double, audit As Double, raw() As Double) As Boolean
    measured = obj
    If fault = "work" Then measured = obj + 0.000001
    RPX_FieldGate = (q = 8 And f = 1# And side = "upper" And fault <> "field")
End Function
Private Sub RPX_AssertInputs(ByVal label As String)
End Sub
Private Function CurrentProgram(pr As RPX_AccuracyProgram) As Boolean
    CurrentProgram = (fault <> "stale")
End Function
Private Sub RPX_AuditUpper()
    commits = commits + 1
End Sub
Private Sub CaptureAccuracyProof(pr As RPX_AccuracyProgram, x() As Double, ByVal dual As Boolean)
End Sub
Private Sub RPX_DiagEvent(ByVal eventName As String, ByVal msg As String)
End Sub
Public Function Probe(ByVal scenario As String, ByVal value As Double) As Variant
    fault = scenario: work = value: commits = 0: XStatus = "RUNNING"
    re = 1: RPX_OrderMode = "upper": RStrengthFactor = 1#
    RMaterials(0).friction = IIf(fault = "friction", 1#, 0#)
    AccuracyNativeCallId = 3: AccuracyNativeDualAuditCallId = IIf(fault = "call", 2, 3)
    AccuracyNativeSolverStatus = IIf(fault = "status", 5, 1)
    AccuracyNativeEquality = IIf(fault = "equality", 1E-8, 0#)
    AccuracyNativeCone = IIf(fault = "cone", 1E-8, 0#)
    AccuracyNativeDualStat = IIf(fault = "stationarity", 1E-7, 0#)
    AccuracyNativeDualCone = IIf(fault = "dual_cone", 1E-8, 0#)
    AccuracyNativeDualObjective = work + IIf(fault = "gap", 1E-6, 0#)
    ReDim xx(0): xx(0) = -1#
    Dim accepted As Boolean
    accepted = RPX_AccuracyPhiZeroUpper()
    Probe = Array(accepted, commits, XStatus, xx(0))
End Function
"""


def main():
    text = SOURCE.read_text(encoding="utf8")
    start = text.index("Public Function RPX_AccuracyPhiZeroUpper()")
    code = text[start:text.index("End Function", start) + len("End Function")]
    win32com.client.gencache.GetClassForCLSID = lambda _: None
    app = win32com.client.DispatchEx("Excel.Application")
    app.Visible = app.DisplayAlerts = app.EnableEvents = False
    try:
        book = app.Workbooks.Add()
        book.VBProject.VBComponents.Add(1).CodeModule.AddFromString(HARNESS + code)
        macro = f"'{book.Name}'!Probe"
        faults = ("disabled friction export no_vector status primal equality cone dual "
                  "call stationarity dual_cone gap work field stale").split()
        for work in (0.75, 1.25):
            assert tuple(app.Run(macro, "valid", work)) == (True, 1, "OPTIMAL", 7.0)
            for fault in faults:
                assert tuple(app.Run(macro, fault, work)) == (False, 0, "RUNNING", -1.0), fault
        print(f"PASS {2 * (len(faults) + 1)} phi-zero upper acceptance checks")
    finally:
        for book in list(app.Workbooks):
            book.Close(False)
        app.Quit()


if __name__ == "__main__":
    main()
