"""Export EXSSAS geometry to the native RPFEM model and affine pressure files.

Uses explicit Davis zero-dilation or associated sensitivity flow policies.
No elastic modulus is needed by limit analysis. Search arc restrictions are not
physical supports. Native upper/lower audits remain enabled.
"""
import argparse
from collections import defaultdict
import json
import hashlib
from pathlib import Path

from shapely.geometry import LineString, Point, Polygon
from exssas_ground import mesh_ground, read_ground, write_json


def free_face_seeds(ground):
    """Optional radial points near c=0 free corners, without changing geometry."""
    import math
    layers=[Polygon(s['polygon']) for s in ground['layers'] if s['cohesion']==0]
    seeds=set()
    for center in ground['ground']:
        owners=[p for p in layers if p.boundary.distance(Point(center))<1e-8]
        for radius in [.5,.1,.02]:
            for degrees in range(0,360,5):
                angle=math.radians(degrees)
                point=(center[0]+radius*math.cos(angle),center[1]+radius*math.sin(angle))
                if any(p.contains(Point(point)) for p in owners):seeds.add(point)
    return sorted(seeds)


def export(ground, mesh, out, *, flow='DAVIS_ZERO_PSI'):
    if flow not in ('DAVIS_ZERO_PSI','ASSOCIATED'):
        raise ValueError('Explicit supported flow policy required')
    if ground['kh'] != 0:
        raise ValueError('Static import only: seismic loading is not silently discarded')
    out = Path(out)
    out.mkdir(parents=True, exist_ok=False)
    xy, tris, parts = mesh['vertices'], mesh['triangles'], mesh['parts']
    materials=[]; material_map={}; part_material={}
    for p in parts:
        s=ground['layers'][p['layer']-1]
        key=(s.get('source_layer',s['id']),p['gamma'],*p['pressure'])
        if key not in material_map:
            material_map[key]=len(materials)
            materials.append((s,p))
        part_material[p['id']]=material_map[key]
    owners = defaultdict(list)
    for tri in tris:
        for a, b in zip(tri, tri[1:] + tri[:1]):
            owners[tuple(sorted((a, b)))].append((a, b))
    xmin, ymin, xmax, ymax = ground['audit']['bounds']
    surface = LineString(ground['ground'])
    bc = []
    for key, adjacent in owners.items():
        if len(adjacent) != 1:
            continue
        a, b = adjacent[0]
        pa, pb = xy[a], xy[b]
        kind, q = 'load', 0.0
        if abs(pa[1]-ymin) < 1e-8 and abs(pb[1]-ymin) < 1e-8:
            kind = 'fixed'
        elif (abs(pa[0]-xmin) < 1e-8 and abs(pb[0]-xmin) < 1e-8) or (abs(pa[0]-xmax) < 1e-8 and abs(pb[0]-xmax) < 1e-8):
            kind = 'roller_x'
        elif LineString([pa, pb]).difference(surface.buffer(1e-7)).length < 1e-6:
            lo, hi = sorted([pa[0], pb[0]])
            for load in ground['loads']:
                if not load['active'] or hi-lo < 1e-10:
                    continue
                overlap = max(0, min(hi, load['x2']) - max(lo, load['x1']))
                if overlap and abs(overlap-(hi-lo)) > 1e-7:
                    raise ValueError('Load endpoint crosses a boundary element: split the input geometry at that X')
                if overlap:
                    # q acts per horizontal width, not per inclined surface length.
                    length = LineString([pa, pb]).length
                    q += load['q'] * (hi-lo) / length
        bc.append([a, b, kind, -1, 0, 0, 0, -q])
    records = [[len(xy), len(tris), len(materials), 0, len(bc), 1000, 1, 8]]
    for s,p in materials:
        records.append([s['cohesion'], s['phi'], p['gamma']])
    records.extend(xy)
    for tri, attr in zip(tris, mesh['attributes']):
        p = parts[attr-1]
        _, px, py = p['pressure']
        # Strength is reduced; prescribed water force stays fixed. Lambda=1
        # means the imported total self weight and surcharge, at every Fs trial.
        records.append([*tri, part_material[attr], -1, -px, -py, 0, -p['gamma']])
    records.extend(bc)

    def text_value(v):
        return json.dumps(v) if isinstance(v, str) else format(v, '.15g')

    (out/'ground.dat').write_text('\n'.join(','.join(map(text_value, r)) for r in records)+'\n', encoding='ascii')
    (out/'pressure.dat').write_text('"EXSSAS_AFFINE_PRESSURE_V1",'+str(len(materials))+'\n'+
        '\n'.join(','.join(format(v,'.15g') for v in p['pressure']) for s,p in materials)+'\n', encoding='ascii')
    write_json(out/'ground.json', ground)
    write_json(out/'mesh.json', mesh)
    write_json(out/'assumptions.json', dict(flow=flow, dilation_deg=0 if flow=='DAVIS_ZERO_PSI' else 'phi',
                flow_interpretation='Davis equivalent associated approximation to zero dilation; not a direct nonassociated solution' if flow=='DAVIS_ZERO_PSI' else 'associated sensitivity case',
                supports='base XY, left/right X',
                external_water='hydrostatic external pressure equals the prescribed internal pressure',
                pore_pressure='piecewise affine; zero outside supplied waterline range',
                native_test='fixed lambda=1 lower witness and upper capacity bound at each Fs; lower capacity alone is not a load-1 certificate with fixed pressure',
                source_search_applies=False))
    write_case_manifest(out)
    return dict(nodes=len(xy), elements=len(tris), parts=len(parts), boundaries=len(bc))


def write_case_manifest(out):
    out=Path(out)
    names=['ground.dat','pressure.dat','ground.json','mesh.json','assumptions.json',
           'original_ground.json','witness.json','witness.dat']
    hashes={name:hashlib.sha256((out/name).read_bytes()).hexdigest() for name in names if (out/name).exists()}
    ground=json.loads((out/'ground.json').read_text(encoding='utf8'))
    manifest=dict(schema='rpfem-exssas-case/1',input_workbook_sha256=ground['source'].get('sha256'),hashes=hashes)
    (out/'case_manifest.json').write_text(json.dumps(manifest,indent=2)+'\n',encoding='utf8')


def verify_case(out):
    out=Path(out)
    manifest=json.loads((out/'case_manifest.json').read_text(encoding='utf8'))
    if manifest.get('schema')!='rpfem-exssas-case/1':raise ValueError('Unknown case manifest')
    if not {'ground.dat','pressure.dat','ground.json','mesh.json','assumptions.json'}<=manifest['hashes'].keys():
        raise ValueError('Incomplete case manifest')
    for name,expected in manifest['hashes'].items():
        if Path(name).name!=name or hashlib.sha256((out/name).read_bytes()).hexdigest()!=expected:
            raise ValueError(f'Case file changed or mixed with another case: {name}')
    return manifest


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('workbook', type=Path)
    p.add_argument('--out', type=Path, required=True)
    p.add_argument('--mesh-area', type=float, default=40)
    p.add_argument('--flow',choices=['DAVIS_ZERO_PSI','ASSOCIATED'],default='DAVIS_ZERO_PSI')
    p.add_argument('--surface-area', type=float, help='Local element area for cohesionless layers exposed at ground surface')
    p.add_argument('--free-face-fans', action='store_true', help='Add radial points near cohesionless free corners; geometry and strength are unchanged')
    a = p.parse_args()
    g = read_ground(a.workbook)
    local = {}
    if a.surface_area:
        from shapely.geometry import Polygon
        surface = LineString(g['ground'])
        local = {s['id']: a.surface_area for s in g['layers'] if s['cohesion']==0 and
                 Polygon(s['polygon']).boundary.intersection(surface).length > 1e-7}
    seeds=free_face_seeds(g) if a.free_face_fans else None
    mesh=mesh_ground(g,a.mesh_area,layer_area=local,seed_points=seeds)
    if a.free_face_fans:mesh['free_face_fans']=dict(radii_m=[.5,.1,.02],angle_step_deg=5,input_points=len(seeds))
    print(json.dumps(export(g, mesh, a.out,flow=a.flow)))


if __name__ == '__main__':
    main()
