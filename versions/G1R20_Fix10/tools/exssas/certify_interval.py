"""Replay both native physical audits before reporting an Fs interval."""
import argparse
import hashlib
import json
import math
from pathlib import Path
import subprocess
import sys
from export_model import verify_case


def physical_signature(g):
    fields=['ground','water','gamma_water','kh']
    result={key:g[key] for key in fields}
    result['layers']=[{key:s[key] for key in ['id','polygon','cohesion','phi','gamma_t','gamma_sat']} for s in g['layers']]
    result['loads']=[{key:q[key] for key in ['active','x1','x2','q']} for q in g['loads']]
    return result


def matching_cases(lower,upper):
    for directory in [lower,upper]:verify_case(directory)
    manifest=verify_case(upper)
    if not {'original_ground.json','witness.json','witness.dat'}<=manifest['hashes'].keys():
        raise ValueError('Upper witness and original ground must be bound to the case manifest')
    a=json.loads((lower/'ground.json').read_text(encoding='utf8'))
    b=json.loads((upper/'original_ground.json').read_text(encoding='utf8'))
    if not a['source'].get('sha256') or a['source']['sha256']!=b['source'].get('sha256'):
        raise ValueError('Different or absent source workbook hash')
    if physical_signature(a)!=physical_signature(b):raise ValueError('Different physical ground conditions')
    la,ua=[json.loads((d/'assumptions.json').read_text(encoding='utf8')) for d in [lower,upper]]
    for key in ['flow','supports','external_water','pore_pressure']:
        if la[key]!=ua[key]:raise ValueError('Different analysis policy: '+key)
    return a['source']['sha256'],la['flow']


def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('--lower-case',type=Path,required=True);p.add_argument('--upper-case',type=Path,required=True)
    p.add_argument('--solution',type=Path,required=True)
    p.add_argument('--lower-fs',type=float,required=True);p.add_argument('--upper-fs',type=float,required=True)
    p.add_argument('--max-relative-width',type=float,default=.02);p.add_argument('--out',type=Path,required=True)
    a=p.parse_args()
    if not all(math.isfinite(v) for v in [a.lower_fs,a.upper_fs,a.max_relative_width]) or not 0<a.lower_fs<a.upper_fs or a.max_relative_width<=0:
        p.error('Positive ordered Fs interval and finite positive width required')
    source,flow=matching_cases(a.lower_case,a.upper_case)
    a.out.mkdir(parents=True,exist_ok=False);runner=Path(__file__).with_name('run_native.py')
    for label,directory,factor,solver in [('lower',a.lower_case,a.lower_fs,'proof'),('upper',a.upper_case,a.upper_fs,'witness')]:
        cmd=[sys.executable,str(runner),str(directory.resolve()),'--fs',str(factor),'--solver',solver,'--mode',label,'--out',str((a.out/label).resolve())]
        if label=='lower':cmd+=['--solution',str(a.solution.resolve())]
        with (a.out/(label+'.console.txt')).open('w',encoding='utf8') as log:
            subprocess.run(cmd,stdout=log,stderr=subprocess.STDOUT,check=True)
    lower=json.loads((a.out/'lower/result.json').read_text(encoding='utf8'));upper=json.loads((a.out/'upper/result.json').read_text(encoding='utf8'))
    lo=lower['trials']['lower']['result'];hi=upper['trials']['upper']['result']
    if lo[0]!='FIXED_LOAD_WITNESS' or not all(math.isfinite(v) for v in lo[1:3]) or abs(lo[1]-1)>1e-9 or lo[2]>1e-7:raise ValueError('Native lower proof rejected: '+str(lo))
    if hi[0]!='UPPER_BOUND_WITNESS' or not all(math.isfinite(v) for v in hi[1:]) or hi[1]!=a.upper_fs or hi[2]>1e-7:raise ValueError('Native upper proof rejected: '+str(hi))
    if lower['template_sha256']!=upper['template_sha256']:raise ValueError('Different native audit templates')
    width=(a.upper_fs-a.lower_fs)/a.lower_fs
    report=dict(status='AUDITED_INTERVAL' if width<=a.max_relative_width else 'AUDITED_INTERVAL_TOO_WIDE',
        input_workbook_sha256=source,flow=flow,global_safety_factor_interval=[a.lower_fs,a.upper_fs],
        relative_width=width,requested_max_relative_width=a.max_relative_width,global_safety_factor=None,
        lower_native_audit=lo,upper_native_audit=hi,
        interpretation='Bounds for the recorded limit-analysis flow policy; Davis is an equivalent associated approximation, not a direct nonassociated solution.',
        evidence_sha256={f'{label}/result.json':hashlib.sha256((a.out/label/'result.json').read_bytes()).hexdigest() for label in ['lower','upper']})
    (a.out/'result.json').write_text(json.dumps(report,indent=2)+'\n',encoding='utf8');print(json.dumps(report))


if __name__=='__main__':main()
