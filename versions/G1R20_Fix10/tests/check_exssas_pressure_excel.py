"""Manufactured static field and independent jump-work check in real VBA."""
import argparse
import hashlib
import json
from pathlib import Path
import shutil
import sys

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'tools/exssas'))
from export_model import export
from run_native import DRIVER as NATIVE_DRIVER

DRIVER='''Option Explicit
Public Function PressureColumnAudit(ByVal modelPath As String, ByVal pressurePath As String) As Variant
 Dim e As Long, k As Long, p As Double, x As Double, y As Double, id As Long
 Dim lowerError As Double, power As Double, key As Variant
 RPX_ReadModel modelPath
 RPX_ExssasPressureRead pressurePath
 RStressScale = 1#
 Call RPX_AssembleLower
 Call RPX_Compile
 ReDim xx(0 To XN - 1)
 For e = 0 To re - 1
  For k = 0 To 5
   RPX_VelocityPosition e, k, x, y
   p = RPX_ExssasPressureAt(e, x, y): id = RPX_StressId(e, k, 0)
   xx(id) = -100# + p: xx(id + 1) = -20# * (2# - y): xx(id + 2) = 0#
  Next k
 Next e
 xx(RLoadVariable) = 1#: XObjective = -1#
 Call RPX_AuditLower
 lowerError = RAudit
 Call RPX_AssembleUpper
 ' Rigid virtual translation v=(1,0): known interface work = 30*2=60.
 ' This tests work assembly, not kinematic admissibility at fixed boundaries.
 For Each key In RWork0.Keys
  If CLng(key) < 12 * re And CLng(key) Mod 2 = 0 Then power = power + CDbl(RWork0(key))
 Next key
 PressureColumnAudit = Array(lowerError, power, RValue)
End Function
Public Function PressureMismatchAudit(ByVal modelPath As String, ByVal pressurePath As String) As Variant
 On Error GoTo Rejected
 RPX_ReadModel modelPath
 RBody0(0, 0) = 1#
 RPX_ExssasPressureRead pressurePath
 PressureMismatchAudit = Array("NOT_REJECTED", RPX_ExssasPressureOn()): Exit Function
Rejected:
 PressureMismatchAudit = Array(Err.Description, RPX_ExssasPressureOn())
End Function
Public Function StoppedColumnAudit(ByVal modelPath As String, ByVal pressurePath As String, ByVal testCase As String) As Variant
 Dim e As Long, k As Long, id As Long, x As Double, y As Double, p As Double
 Dim expectedFactor As Double, stoppedReason As String, checked As Variant
 RPX_ReadModel modelPath
 RPX_ExssasPressureRead pressurePath
 RPX_SetAnalysisPolicy "ASSOCIATED"
 RStrengthFactor = 1#: RStressScale = 1#: XCancel = False
 Call RPX_AssembleLower
 Call RPX_FixLowerLoad(1#)
 Call RPX_Compile
 ReDim xx(0 To XN - 1)
 For e = 0 To re - 1
  For k = 0 To 5
   RPX_VelocityPosition e, k, x, y
   p = RPX_ExssasPressureAt(e, x, y): id = RPX_StressId(e, k, 0)
   xx(id) = -100# + p: xx(id + 1) = -20# * (2# - y)
  Next k
 Next e
 xx(RLoadVariable) = 1#: expectedFactor = 1#: stoppedReason = "CONIC_NOT_CONVERGED"
 If testCase = "stress" Then xx(RPX_StressId(0, 0, 0)) = xx(RPX_StressId(0, 0, 0)) + 1#
 If testCase = "load" Then xx(RLoadVariable) = 0.9
 If testCase = "factor" Then expectedFactor = 2#
 If testCase = "stop" Then stoppedReason = "OTHER_ERROR"
 If testCase = "cancel" Then XCancel = True
 checked = EXSSASStoppedLowerAudit(expectedFactor, stoppedReason)
 XCancel = False
 StoppedColumnAudit = checked
End Function
'''


def main():
    import win32com.client
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('--out',type=Path,required=True);a=p.parse_args()
    a.out.mkdir(parents=True,exist_ok=False)
    xy=[[0,0],[1,0],[2,0],[0,2],[1,2],[2,2]]
    polygons=[[[0,0],[1,0],[1,2],[0,2],[0,0]],[[1,0],[2,0],[2,2],[1,2],[1,0]]]
    g=dict(source={'name':'synthetic column'},kh=0,ground=[[0,2],[2,2]],loads=[],
           audit=dict(bounds=[0,0,2,2],area=4),layers=[dict(id=i+1,polygon=poly,cohesion=1000,phi=0,gamma_t=20,gamma_sat=20) for i,poly in enumerate(polygons)])
    mesh=dict(vertices=xy,triangles=[[0,1,4],[0,4,3],[1,2,5],[1,5,4]],attributes=[1,1,2,2],
              parts=[dict(id=i+1,layer=i+1,gamma=20,pressure=([30,0,0] if i==0 else [0,0,0]),polygon=poly) for i,poly in enumerate(polygons)])
    export(g,mesh,a.out/'model')
    source=ROOT/'delivery/RPFEM_20261207_G1R20_Fix10.xlsm'
    digest=hashlib.sha256(source.read_bytes()).hexdigest()
    target=a.out/'pressure_column.xlsm';shutil.copy2(source,target)
    shutil.copy2(ROOT/'delivery/rpfem_native_x64.dll',a.out)
    win32com.client.gencache.GetClassForCLSID=lambda _:None
    app=win32com.client.DispatchEx('Excel.Application');app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1
    try:
        wb=app.Workbooks.Open(str(target.resolve()),UpdateLinks=0)
        for path in (ROOT/'src/vba').glob('*.bas'):
            comp=wb.VBProject.VBComponents(path.stem)
            code='\n'.join(s for s in path.read_text(encoding='utf-8-sig').splitlines() if not s.startswith('Attribute VB_'))
            comp.CodeModule.DeleteLines(1,comp.CodeModule.CountOfLines);comp.CodeModule.AddFromString(code)
        comp=wb.VBProject.VBComponents.Add(1);comp.Name='PressureColumnQA';comp.CodeModule.AddFromString(DRIVER)
        comp=wb.VBProject.VBComponents.Add(1);comp.Name='EXSSASNativeDriver';comp.CodeModule.AddFromString(NATIVE_DRIVER)
        ctl=app.VBE.CommandBars.FindControl(1,578)
        if ctl.Enabled:ctl.Execute()
        assert not app.VBE.CommandBars.FindControl(1,578).Enabled
        result=list(app.Run("'"+wb.Name+"'!PressureColumnAudit",str((a.out/'model/ground.dat').resolve()),str((a.out/'model/pressure.dat').resolve())))
        assert result[0]<1e-10,result
        assert abs(result[1]-60)<1e-10,result
        mismatch=list(app.Run("'"+wb.Name+"'!PressureMismatchAudit",str((a.out/'model/ground.dat').resolve()),str((a.out/'model/pressure.dat').resolve())))
        assert mismatch==['EXSSAS_PRESSURE_BODY_GRADIENT_MISMATCH',False],mismatch
        model_path=str((a.out/'model/ground.dat').resolve());pressure_path=str((a.out/'model/pressure.dat').resolve())
        stopped={}
        for variant in ['valid','stress','load','factor','stop','cancel']:
            checked=list(app.Run("'"+wb.Name+"'!StoppedColumnAudit",model_path,pressure_path,variant))
            stopped[variant]=checked
            assert (checked[0]=='FIXED_LOAD_WITNESS')==(variant=='valid'),(variant,checked)
        native=list(app.Run("'"+wb.Name+"'!EXSSASNativeTrial",model_path,pressure_path,1,'lower','DAVIS_ZERO_PSI',True))
        assert native[0]=='FIXED_LOAD_WITNESS' and abs(native[1]-1)<1e-9,native
        record=dict(passed=True,lower_physical_audit=result[0],known_jump_work=result[1],expected_jump_work=60,mismatched_body_rejected=True,
                    stopped_candidate_checks=stopped,native_fixed_load=native,
                    description='Total traction continuous; effective traction jump=30 kPa across a 2m interface; gamma=20 kN/m3.')
        (a.out/'result.json').write_text(json.dumps(record,indent=2)+'\n',encoding='utf8')
        wb.Save();wb.Close(False)
        print(json.dumps(record))
    finally:
        for w in list(app.Workbooks):w.Close(False)
        app.Quit()
    assert hashlib.sha256(source.read_bytes()).hexdigest()==digest


if __name__=='__main__':main()
