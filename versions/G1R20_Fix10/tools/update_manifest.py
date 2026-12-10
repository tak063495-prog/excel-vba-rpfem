"""Refresh SOURCE_MANIFEST.json and CP932 import/ files for G1R20_Fix10 from src/vba."""
from pathlib import Path
import hashlib, json

ROOT = Path(__file__).resolve().parents[1]
BASE = ROOT.parent / 'G1R20_Fix9rc9d'

def sha(p):
    return hashlib.sha256(Path(p).read_bytes()).hexdigest()

def to_crlf(data: bytes) -> bytes:
    return data.replace(b'\r\n', b'\n').replace(b'\n', b'\r\n')

base = json.loads((BASE / 'SOURCE_MANIFEST.json').read_text(encoding='utf8'))
m = json.loads((ROOT / 'SOURCE_MANIFEST.json').read_text(encoding='utf8'))
changed = []
for name in sorted(set(base['modules']) | {p.name for p in (ROOT / 'src/vba').glob('*.bas')}):
    src = ROOT / 'src/vba' / name
    raw = to_crlf(src.read_bytes())
    src.write_bytes(raw)
    if name in base['modules'] and sha(src) == base['modules'][name]['utf8_sha256']:
        imp = ROOT / 'import' / name
        imp.write_bytes(raw.decode('utf8').encode('cp932'))
        m['modules'][name] = dict(base['modules'][name])
        assert sha(imp) == base['modules'][name]['cp932_sha256'], name
        continue
    imp = ROOT / 'import' / name
    imp.write_bytes(raw.decode('utf8').encode('cp932'))
    m['modules'][name] = {'utf8_sha256': sha(src), 'cp932_sha256': sha(imp)}
    changed.append(name)

# Preserve workbook module CRLF & manifest hashes
for name, row in m['workbook_modules'].items():
    for pk, hk in [('utf8_path', 'utf8_sha256'), ('cp932_path', 'cp932_sha256')]:
        p = ROOT / row[pk]
        p.write_bytes(to_crlf(p.read_bytes()))
        row[hk] = sha(p)

m.update(
    schema='rpfem.g1r20.fix10.sources.v1',
    version='G1R20_Fix10_candidate',
    base_version='G1R20_Fix9rc9d',
    base_manifest_sha256=sha(BASE / 'SOURCE_MANIFEST.json'),
    changed_modules=changed,
    base_module_sha256={k: v['utf8_sha256'] for k, v in base['modules'].items()},
    scope=(
        'G1R20 Fix10 speed optimization candidate on top of Fix9 rc9d (same unified DLL rpfem_native_x64.dll): '
        '(1) direct array-based equality/cone/objective assembly in RPX_Conic/RPX_Upper/RPX_Lower removing Scripting.Dictionary COM overhead; '
        '(2) preserve prepared compiled program across dual-guide and thin-below-root Fs trials in RPX_Fs with drift-free RPX_RefreshUpper; '
        '(3) replace hot-loop WorksheetFunction.Max COM calls and redundant export in RPX_AccuracyNative; '
        '(4) lookup-table RPX_ExactDouble in RPX_Guard; '
        '(5) native-accelerated HBorder using existing DLL vector ops, scalar-cone HBuildHh/zero HDPrepare fast paths, skip diagnostic HBackward/best-loop when HSD_LINEAR_TRACE=0, default HSD_LINEAR_TRACE=0. '
        '(6) Issue #40: convert remaining HSD durations to deadlines from the original solve clock in common, upper/lower and protection clamps. '
        'Physics, constitutive model, Davis policy, q8 audit, tolerances, and root criteria unchanged.'
    ),
    validation_warning='Candidate; validated by same-machine A/B benchmarks and independent physical audits.'
)
payload = {k: m[k] for k in ('modules', 'workbook_modules')}
m['source_bundle_sha256'] = hashlib.sha256(
    json.dumps(payload, sort_keys=True, separators=(',', ':')).encode('utf8')
).hexdigest()
(ROOT / 'SOURCE_MANIFEST.json').write_text(json.dumps(m, indent=2, ensure_ascii=False) + '\n', encoding='utf8')
print('changed:', len(changed), changed)
