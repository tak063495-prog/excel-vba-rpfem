"""Run a fixed-Fs native upper/lower capacity pair in an owned Excel copy."""
import argparse
import hashlib
import json
import math
from pathlib import Path
import shutil
import time


DRIVER = '''Option Explicit
Private Sub EXSSASFlow(ByVal flow As String)
 Dim m As Long
 RRawAuditEnabled = True
 Select Case flow
 Case "DAVIS_ZERO_PSI"
  For m = 0 To RM - 1: RMaterials(m).dilation = 0#: Next m
  RPX_SetAnalysisPolicy "DAVIS_EQUIVALENT"
 Case "ASSOCIATED"
  For m = 0 To RM - 1: RMaterials(m).dilation = RMaterials(m).friction: Next m
  RPX_SetAnalysisPolicy "ASSOCIATED"
 Case Else: Err.Raise 5, , "EXSSAS_FLOW_POLICY_REQUIRED"
 End Select
End Sub
Public Function EXSSASWedgeAudit(ByVal modelPath As String, ByVal pressurePath As String, ByVal factor As Double, ByVal witnessPath As String, ByVal flow As String) As Variant
 Dim f As Integer, count As Long, e As Long, k As Long, i As Long, flag As Long
 Dim vx As Double, vy As Double, work As Double, moving() As Boolean, strengthC As Double, strengthPhi As Double, expectedPhi As Double
 On Error GoTo Failed
 RPX_ReadModel modelPath: EXSSASFlow flow: RPX_ExssasPressureRead pressurePath: RStrengthFactor = factor: RStressScale = 1#
 f = FreeFile: Open witnessPath For Input As #f
 Input #f, count, vx, vy, expectedPhi
 If count <> re Or vy >= 0# Then Err.Raise 5, , "WITNESS_HEADER"
 ReDim moving(0 To re - 1)
 For e = 0 To re - 1
  Input #f, flag
  If flag <> 0 And flag <> 1 Then Err.Raise 5, , "WITNESS_FLAG"
  moving(e) = (flag = 1)
  If moving(e) Then
   If RMaterials(RMatId(e)).cohesion <> 0# Or RBody0(e, 0) <> 0# Or RBody0(e, 1) <> 0# Then Err.Raise 5, , "WITNESS_NOT_DRY_COHESIONLESS"
   RPX_StrengthAt e, factor, strengthC, strengthPhi
   If Abs(strengthPhi - expectedPhi) > 0.000000000001 Then Err.Raise 5, , "WITNESS_FLOW_POLICY_MISMATCH"
   work = work + RArea(e) * (vx * RBody1(e, 0) + vy * RBody1(e, 1)) / RStressScale
  End If
 Next e
 Close #f
 If work <= 0# Then Err.Raise 5, , "WITNESS_NONPOSITIVE_WORK"
 Call RPX_AssembleUpper
 Call RPX_Compile
 ReDim xx(0 To XN - 1)
 For e = 0 To re - 1
  If moving(e) Then
   For k = 0 To 5: xx(12 * e + 2 * k) = vx / work: xx(12 * e + 2 * k + 1) = vy / work: Next k
  End If
 Next e
 XObjective = 0#
 For i = 0 To XN - 1: XObjective = XObjective + XQ(i) * xx(i) * XQScale: Next i
 RPX_AuditUpper
 If RAudit > 0.0000001 Or Abs(RReferenceWork - 1#) > 0.0000001 Or Abs(RDissipation) > 0.0000001 Or Abs(RFixedWork) > 0.0000001 Then Err.Raise 5, , "WITNESS_AUDIT_REJECTED"
 EXSSASWedgeAudit = Array("UPPER_BOUND_WITNESS", factor, RAudit, RDissipation, RReferenceWork, RFixedWork): Exit Function
Failed:
 EXSSASWedgeAudit = Array("ERROR", Err.Number, Err.Description)
End Function
Public Function EXSSASExport(ByVal modelPath As String, ByVal pressurePath As String, ByVal factor As Double, ByVal mode As String, ByVal outPath As String, ByVal flow As String, Optional ByVal fixedLower As Boolean = False) As String
 Dim f As Integer, i As Long, j As Long, k As Long, r As Long, count As Long, value As Double
 On Error GoTo Failed
 RPX_ReadModel modelPath: EXSSASFlow flow: RPX_ExssasPressureRead pressurePath: RStrengthFactor = factor
 If mode = "lower" Then RPX_AssembleLower Else RPX_AssembleUpper
 If mode = "lower" And fixedLower Then
  Call RPX_FixLowerLoad(1#)
  RLowerEqRoles.Add "FIXED_REFERENCE_LOAD"
 End If
 RPX_Compile
 f = FreeFile: Open outPath For Binary Access Write As #f
 RPX_ExchangeMagic f, "EXSSAS01": Put #f, , XN: Put #f, , XM: Put #f, , XB: Put #f, , XQScale
 For i = 0 To XN - 1: value = XQ(i): Put #f, , value: Next i
 For i = 0 To XM - 1
  count = XEPtr(i + 1) - XEPtr(i): Put #f, , count: value = XERhs(i): Put #f, , value
  For j = XEPtr(i) To XEPtr(i + 1) - 1: Put #f, , XEId(j): value = XEVal(j): Put #f, , value: Next j
 Next i
 For k = 0 To XB - 1
  Put #f, , XC(k).dimn
  For r = 0 To XC(k).dimn - 1
   Put #f, , XC(k).count: value = XC(k).offset(r): Put #f, , value
   For j = 0 To XC(k).count - 1: Put #f, , XC(k).ids(j): value = XC(k).coef(r, j): Put #f, , value: Next j
  Next r
 Next k
 Close #f
 If mode = "lower" Then
  f = FreeFile: Open outPath & ".roles" For Output As #f
  For i = 1 To RLowerEqRoles.Count: Print #f, RLowerEqRoles(i): Next i
  Close #f
 End If
 EXSSASExport = "PASS": Exit Function
Failed:
 On Error Resume Next: Close #f
 EXSSASExport = "ERROR|" & Err.Description
End Function
Public Function EXSSASAudit(ByVal path As String, ByVal mode As String, Optional ByVal fixedLower As Boolean = False) As Variant
 Dim f As Integer, i As Long
 On Error GoTo Failed
 ReDim xx(0 To XN - 1): f = FreeFile: Open path For Binary Access Read As #f
 XObjective = 0#
 For i = 0 To XN - 1: Get #f, , xx(i): XObjective = XObjective + XQ(i) * xx(i) * XQScale: Next i
 Close #f
 RRawAuditEnabled = True
 If mode = "lower" Then RPX_AuditLower Else RPX_AuditUpper
 If RAudit > 0.0000001 Or Not RPX_SchurFinite(RValue) Then Err.Raise 5, , "EXSSAS_CANDIDATE_PHYSICAL_AUDIT_REJECTED"
 If mode = "lower" And fixedLower Then
  If Abs(RValue - 1#) > 0.000000001 Then Err.Raise 5, , "EXSSAS_FIXED_REFERENCE_LOAD_MISMATCH"
  EXSSASAudit = Array("FIXED_LOAD_WITNESS", RValue, RAudit, XObjective): Exit Function
 End If
 EXSSASAudit = Array("AUDITED", RValue, RAudit, XObjective): Exit Function
Failed:
 EXSSASAudit = Array("ERROR", Err.Number, Err.Description)
End Function
Public Function EXSSASStoppedLowerAudit(ByVal factor As Double, ByVal stoppedReason As String) As Variant
 On Error GoTo Rejected
 If stoppedReason <> "CONIC_NOT_CONVERGED" Or XCancel Or RStrengthFactor <> factor Then
  EXSSASStoppedLowerAudit = Array("UNRESOLVED_STOP_SCOPE", stoppedReason): Exit Function
 End If
 RRawAuditEnabled = True
 Call RPX_AuditLower(True)
 If RPhysicalGateAccepted And Abs(RValue - 1#) <= 0.000000001 Then
  EXSSASStoppedLowerAudit = Array("FIXED_LOAD_WITNESS", RValue, RAudit, "OPTIMIZER_STOPPED", stoppedReason)
 Else
  EXSSASStoppedLowerAudit = Array("UNRESOLVED_NATIVE_CANDIDATE", stoppedReason, RPhysicalGateReason, RAudit)
 End If
 Exit Function
Rejected:
 EXSSASStoppedLowerAudit = Array("UNRESOLVED_NATIVE_CANDIDATE", stoppedReason, Err.Description)
End Function
Public Function EXSSASNativeTrial(ByVal modelPath As String, ByVal pressurePath As String, ByVal factor As Double, ByVal mode As String, ByVal flow As String, Optional ByVal fixedLower As Boolean = False) As Variant
 Dim stoppedNumber As Long, stoppedText As String
 On Error GoTo Failed
 RPX_ReadModel modelPath
 EXSSASFlow flow
 RPX_ExssasPressureRead pressurePath
 RStrengthFactor = factor
 If mode = "lower" Then RPX_AssembleLower Else RPX_AssembleUpper
 If mode = "lower" And fixedLower Then
  Call RPX_FixLowerLoad(1#)
  RLowerEqRoles.Add "FIXED_REFERENCE_LOAD"
 End If
 RPX_Optimize False, mode
 If mode = "lower" Then RPX_AuditLower Else RPX_AuditUpper
 If mode = "lower" And fixedLower Then
  If Abs(RValue - 1#) > 0.000000001 Then Err.Raise 5, , "EXSSAS_FIXED_REFERENCE_LOAD_MISMATCH"
  EXSSASNativeTrial = Array("FIXED_LOAD_WITNESS", RValue, RAudit, XResidual, XGap, XIteration, RPX_AuditRejected): Exit Function
 End If
 EXSSASNativeTrial = Array(XStatus, RValue, RAudit, XResidual, XGap, XIteration, RPX_AuditRejected)
 Exit Function
Failed:
 stoppedNumber = Err.Number: stoppedText = Err.Description
 If fixedLower And mode = "lower" And stoppedNumber = 5 And stoppedText = "CONIC_NOT_CONVERGED" Then
  Err.Clear
  EXSSASNativeTrial = EXSSASStoppedLowerAudit(factor, stoppedText)
 Else
  EXSSASNativeTrial = Array("ERROR", stoppedNumber, stoppedText)
 End If
End Function
'''


def main():
    import win32com.client
    import win32gui
    import win32process
    from datetime import datetime, timezone
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('model_directory', type=Path)
    p.add_argument('--out', required=True, type=Path)
    p.add_argument('--fs', type=float, default=1)
    p.add_argument('--mode', choices=['pair', 'lower', 'upper'], default='pair')
    p.add_argument('--solver', choices=['native', 'clarabel', 'witness', 'proof'], default='native')
    p.add_argument('--solution',type=Path,help='Binary lower stress field to replay through the original native audit')
    p.add_argument('--lower-capacity', action='store_true',
                   help='Diagnostic free-lambda lower capacity; does not certify lambda=1 with fixed pore pressure')
    p.add_argument('--polish-equalities',action='store_true',help='Optional equality correction followed by all original cone and native physical audits')
    a = p.parse_args()
    if not math.isfinite(a.fs) or a.fs <= 0:
        p.error('Fs must be positive')
    if a.solver=='proof' and (a.mode!='lower' or a.lower_capacity or a.solution is None):
        p.error('Proof replay requires --mode lower, --solution and fixed reference load')
    if a.solution is not None and a.solver!='proof':p.error('--solution requires --solver proof')
    if a.polish_equalities and a.solver!='clarabel':p.error('--polish-equalities requires --solver clarabel')
    root = Path(__file__).resolve().parents[2]
    from export_model import verify_case
    case_manifest=verify_case(a.model_directory)
    assumptions=json.loads((a.model_directory/'assumptions.json').read_text(encoding='utf8'))
    flow=assumptions['flow']
    if flow not in ('DAVIS_ZERO_PSI','ASSOCIATED'):raise ValueError('Unsupported case flow policy')
    a.out.mkdir(parents=True, exist_ok=False)
    source = root/'delivery/RPFEM_20261207_G1R20_Fix10.xlsm'
    digest = hashlib.sha256(source.read_bytes()).hexdigest()
    target = a.out/'RPFEM_EXSSAS_runtime.xlsm'
    shutil.copy2(source, target)
    shutil.copy2(root/'delivery/rpfem_native_x64.dll', a.out)
    preexisting = set()
    def record_excel(hwnd, unused):
        if win32gui.GetClassName(hwnd) == 'XLMAIN':
            preexisting.add(win32process.GetWindowThreadProcessId(hwnd)[1])
        return True
    win32gui.EnumWindows(record_excel, None)
    win32com.client.gencache.GetClassForCLSID = lambda _: None
    app = win32com.client.DispatchEx('Excel.Application')
    pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]
    if not pid or pid in preexisting:
        raise RuntimeError('Dispatch did not create a separate Excel process; no existing instance was modified.')
    (a.out/'excel_owner.json').write_text(json.dumps(dict(pid=pid,preexisting_pids=sorted(preexisting),
        owned_separate_instance=True,created_utc=datetime.now(timezone.utc).isoformat()),indent=2),encoding='utf8')
    app.Visible = False
    app.DisplayAlerts = False
    app.EnableEvents = False
    app.AutomationSecurity = 1
    try:
        wb = app.Workbooks.Open(str(target.resolve()), UpdateLinks=0)
        for path in (root/'src/vba').glob('*.bas'):
            comp = wb.VBProject.VBComponents(path.stem)
            text = '\n'.join(s for s in path.read_text(encoding='utf-8-sig').splitlines() if not s.startswith('Attribute VB_'))
            comp.CodeModule.DeleteLines(1, comp.CodeModule.CountOfLines)
            comp.CodeModule.AddFromString(text)
        comp = wb.VBProject.VBComponents.Add(1)
        comp.Name = 'EXSSASNativeDriver'
        comp.CodeModule.AddFromString(DRIVER)
        ctl = app.VBE.CommandBars.FindControl(1, 578)
        if ctl.Enabled:
            ctl.Execute()
        if app.VBE.CommandBars.FindControl(1, 578).Enabled:
            raise RuntimeError('Native workbook did not compile')
        wb.Save()
        ground=json.loads((a.model_directory/'ground.json').read_text(encoding='utf8'))
        record = dict(fs=a.fs, template_sha256=digest, input_workbook_sha256=ground['source'].get('sha256'),
                      method='RPFEM '+flow+' limit analysis', assumptions=assumptions, numerical_solver=a.solver,case_manifest=case_manifest,
                      lower_load_policy='CAPACITY_ONLY_NOT_A_LOAD1_WITNESS' if a.lower_capacity else 'FIXED_REFERENCE_LOAD_1',
                      global_safety_factor=None, trials={})
        for mode in (['upper'] if a.solver=='witness' else ['lower', 'upper'] if a.mode == 'pair' else [a.mode]):
            start = time.perf_counter()
            model_path = str((a.model_directory/'ground.dat').resolve())
            pressure_path = str((a.model_directory/'pressure.dat').resolve())
            if a.solver == 'witness':
                result=list(app.Run("'"+wb.Name+"'!EXSSASWedgeAudit",model_path,pressure_path,a.fs,
                                    str((a.model_directory/'witness.dat').resolve()),flow))
            elif a.solver == 'native':
                result = list(app.Run("'"+wb.Name+"'!EXSSASNativeTrial", model_path, pressure_path, a.fs, mode,flow,not a.lower_capacity))
            else:
                binary = a.out/(mode+'.conic')
                status = app.Run("'"+wb.Name+"'!EXSSASExport", model_path, pressure_path, a.fs, mode, str(binary.resolve()),flow,not a.lower_capacity)
                if status != 'PASS':
                    raise RuntimeError(status)
                if a.solver=='proof':
                    import struct
                    import numpy as np
                    n=struct.unpack_from('<i',binary.read_bytes(),8)[0]
                    payload=a.solution.read_bytes()
                    if len(payload)!=n*8:raise ValueError('Proof stress field length does not match this native program')
                    candidate=np.frombuffer(payload,dtype='<f8')
                    if not np.isfinite(candidate).all():raise ValueError('Nonfinite proof stress field')
                    metrics=dict(solver='proof replay; no numerical optimization',accepted_numerically=True,
                                 source_solution_sha256=hashlib.sha256(payload).hexdigest())
                else:
                    from conic_solver import solve_export
                    candidate, metrics = solve_export(binary,polish=a.polish_equalities)
                (a.out/(mode+'.solver.json')).write_text(json.dumps(metrics, indent=2)+'\n', encoding='utf8')
                if not metrics['accepted_numerically']:
                    result = ['UNRESOLVED', metrics]
                else:
                    solution = a.out/(mode+'.solution')
                    candidate.astype('<f8').tofile(solution)
                    result = list(app.Run("'"+wb.Name+"'!EXSSASAudit", str(solution.resolve()), mode,not a.lower_capacity))
            record['trials'][mode] = dict(result=result, seconds=time.perf_counter()-start)
            record['evidence_sha256']={path.name:hashlib.sha256(path.read_bytes()).hexdigest()
                for path in a.out.iterdir() if path.suffix in ('.conic','.solution')}
            (a.out/'result.json').write_text(json.dumps(record, ensure_ascii=False, indent=2)+'\n', encoding='utf-8')
            print(mode, json.dumps(result, ensure_ascii=False), flush=True)
        wb.Save()
        wb.Close(False)
    finally:
        for w in list(app.Workbooks):
            w.Close(False)
        app.Quit()
    assert hashlib.sha256(source.read_bytes()).hexdigest() == digest


if __name__ == '__main__':
    main()
