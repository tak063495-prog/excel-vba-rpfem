"""Rebuild the isolated candidate, audit all embedded modules, refresh hashes."""
import argparse
import hashlib
import json
import re
from pathlib import Path
import shutil

ROOT=Path(__file__).resolve().parents[2]


def sha(path):return hashlib.sha256(Path(path).read_bytes()).hexdigest()
def normalized(text):
    text='\n'.join(s.rstrip() for s in text.replace('\r','').splitlines() if not s.startswith('Attribute VB_')).strip()
    # VBIDE changes shared identifier casing on compile. Literal strings and
    # comments remain byte-sensitive; only VBA identifiers are case-folded.
    return re.sub(r'"(?:[^"]|"")*"|\'[^\n]*|[A-Za-z_]\w*',
                  lambda m:m[0] if m[0].startswith(('"',"'")) else m[0].lower(),text)


def main():
    import win32com.client
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('--out',type=Path,required=True);a=p.parse_args()
    a.out.mkdir(parents=True,exist_ok=False)
    source=ROOT/'delivery/RPFEM_20261207_G1R20_Fix10.xlsm';before=sha(source)
    candidate=a.out/source.name;shutil.copy2(source,candidate)
    modules=sorted((ROOT/'src/vba').glob('*.bas'))
    win32com.client.gencache.GetClassForCLSID=lambda _:None
    app=win32com.client.DispatchEx('Excel.Application');app.Visible=False;app.DisplayAlerts=False;app.EnableEvents=False;app.AutomationSecurity=1
    try:
        wb=app.Workbooks.Open(str(candidate.resolve()),UpdateLinks=0)
        for path in modules:
            cm=wb.VBProject.VBComponents(path.stem).CodeModule
            cm.DeleteLines(1,cm.CountOfLines)
            cm.AddFromString('\n'.join(s for s in path.read_text(encoding='utf-8-sig').splitlines() if not s.startswith('Attribute VB_')))
        ctl=app.VBE.CommandBars.FindControl(1,578)
        if ctl.Enabled:ctl.Execute()
        assert not app.VBE.CommandBars.FindControl(1,578).Enabled,'Compile rejected'
        wb.Save();wb.Close(False)
        wb=app.Workbooks.Open(str(candidate.resolve()),UpdateLinks=0,ReadOnly=True)
        for path in modules:
            cm=wb.VBProject.VBComponents(path.stem).CodeModule
            assert normalized(cm.Lines(1,cm.CountOfLines))==normalized(path.read_text(encoding='utf-8-sig')),path.name
        ctl=app.VBE.CommandBars.FindControl(1,578)
        if ctl.Enabled:ctl.Execute()
        assert not app.VBE.CommandBars.FindControl(1,578).Enabled,'Reopen compile rejected'
        wb.Close(False)
    finally:
        for wb in list(app.Workbooks):wb.Close(False)
        app.Quit()
    assert sha(source)==before,'Source changed during candidate build'
    shutil.copy2(candidate,source)
    manifest_path=ROOT/'SOURCE_MANIFEST.json';m=json.loads(manifest_path.read_text(encoding='utf8'))
    changed=set(m['changed_modules'])
    for path in modules:
        raw=path.read_bytes().replace(b'\r\n',b'\n').replace(b'\n',b'\r\n');path.write_bytes(raw)
        imported=ROOT/'import'/path.name;imported.write_bytes(raw.decode('utf8').encode('cp932'))
        row=dict(utf8_sha256=sha(path),cp932_sha256=sha(imported))
        if m['modules'].get(path.name)!=row:changed.add(path.name)
        m['modules'][path.name]=row
    m['standard_module_count']=len(modules);m['changed_modules']=sorted(changed)
    m['scope']=('Fix10 performance and issue40 budget corrections, plus opt-in EXSSAS ground import. '
                'Affine prescribed pressure uses b-grad(u), known effective traction jumps and matching upper work/audits. '
                'No optimizer failure is promoted to collapse. Original non-import workflows keep zero prescribed jumps. '
                'EXSSAS multi-layer kinematic witnesses certify upper bounds only; P06A/P06N completion is not claimed.')
    payload={k:m[k] for k in ('modules','workbook_modules')}
    m['source_bundle_sha256']=hashlib.sha256(json.dumps(payload,sort_keys=True,separators=(',',':')).encode('utf8')).hexdigest()
    manifest_path.write_text(json.dumps(m,ensure_ascii=False,indent=2)+'\n',encoding='utf8')
    report=dict(state='PASS',compile='PASS',reopen_compile='PASS',embedded_modules=len(modules),
                embedded_comparison='VBA identifiers case-insensitive; literal strings and comments preserved',
                source_book_sha256=before,workbook_sha256=sha(source),
                source_bundle_sha256=m['source_bundle_sha256'],p06_native_complete_claimed=False)
    vp=ROOT/'delivery/WORKBOOK_VALIDATION.json';validation=json.loads(vp.read_text(encoding='utf8'))
    validation['previous_workbook_sha256']=before;validation['workbook_sha256']=sha(source)
    validation['exssas_import_build']=report
    vp.write_text(json.dumps(validation,ensure_ascii=False,indent=2)+'\n',encoding='utf8')
    sums=ROOT/'SHA256SUMS.txt';rows=[]
    for line in sums.read_text(encoding='utf8').splitlines():
        if not line.strip():rows.append('');continue
        _,name=line.split(None,1);name=name.strip()
        rows.append(sha(ROOT.parents[1]/name)+'  '+name)
    sums.write_bytes(('\n'.join(rows)+'\n').encode('utf8'))
    (a.out/'build.json').write_text(json.dumps(report,indent=2)+'\n',encoding='utf8')
    print(json.dumps(report))


if __name__=='__main__':main()
