"""Construct an explicit native upper-bound mechanism in a dry c=0 free face.

The rigid triangular wedge and its discontinuous velocity are checked by the
production q8 upper-bound audit. This certifies an UPPER bound only, and never
substitutes an optimizer failure for a collapse mechanism.
"""
import argparse
import copy
import json
import math
from pathlib import Path

from shapely.geometry import LineString,Point,Polygon
from exssas_ground import audit_geometry,mesh_ground,partition,read_ground,water_level,write_json
from export_model import export,write_case_manifest


def witness_case(g, *, layer_id, start_x, stop_x, factor, max_area, flow='DAVIS_ZERO_PSI'):
    if flow not in ('DAVIS_ZERO_PSI','ASSOCIATED'):raise ValueError('Unsupported flow policy')
    if not 1<=layer_id<=len(g['layers']) or not all(math.isfinite(v) for v in [start_x,stop_x,factor,max_area]) or factor<=0:
        raise ValueError('Finite interval, positive Fs and valid layer ID required')
    s=g['layers'][layer_id-1]
    if s['cohesion']!=0 or s['phi']<=0 or g['kh']!=0:
        raise ValueError('Requires static homogeneous c=0, phi>0 material')
    surface=LineString(g['ground'])
    segments=[]
    for a,b in zip(g['ground'],g['ground'][1:]):
        if a[0]<=start_x<stop_x<=b[0]:segments.append((a,b))
    if len(segments)!=1:raise ValueError('Specify an interval within one increasing-X free face')
    a,b=segments[0]; slope=(b[1]-a[1])/(b[0]-a[0])
    if slope<=0:raise ValueError('This witness currently supports an uphill-to-right dry face')
    tan_phi=math.tan(math.radians(s['phi']))/factor
    if flow=='DAVIS_ZERO_PSI':tan_phi=tan_phi/math.sqrt(1+tan_phi**2)
    if slope<=tan_phi:raise ValueError('Requested Fs is below the dry free-face upper bound')
    top=lambda x:a[1]+slope*(x-a[0])
    h=(stop_x-start_x)*(slope-tan_phi)/2
    pa=(start_x,top(start_x));pb=(stop_x,top(stop_x));pc=(stop_x,top(stop_x)-h)
    wedge=Polygon([pa,pc,pb])
    soil=Polygon(s['polygon'])
    if wedge.difference(soil).area>1e-9 or LineString([pa,pb]).difference(surface.buffer(1e-9)).length>1e-8:
        raise ValueError('Wedge is not wholly inside this material and on its free surface')
    for load in g['loads']:
        if load['active'] and min(stop_x,load['x2'])>max(start_x,load['x1']):
            raise ValueError('Surface surcharge on this witness interval is not yet supported')
    for x,y in wedge.exterior.coords:
        level=water_level(g,x)
        if level is not None and level>y:raise ValueError('Witness must remain dry')
    if any(p['wet'] and Polygon(p['polygon']).intersection(wedge).area>1e-12 for p in partition(g)):
        raise ValueError('Water crosses the interior of the proposed witness')
    # Insert the shared cut explicitly. Boolean subtraction of two nominally
    # collinear floating-point lines can leave a spurious 1-ulp closed hole.
    ring=list(soil.exterior.coords[:-1]);remainder_ring=[];inserted=0
    for u,v in zip(ring,ring[1:]+ring[:1]):
        remainder_ring.append(u);edge=LineString([u,v])
        if edge.distance(Point(pa))<1e-9 and edge.distance(Point(pb))<1e-9:
            remainder_ring.extend([pa,pc,pb] if u[0]<v[0] else [pb,pc,pa]);inserted+=1
    if inserted!=1:raise ValueError('Witness top must lie on one physical polygon edge')
    remainder=Polygon(remainder_ring)
    if remainder.geom_type!='Polygon' or remainder.interiors:
        raise ValueError('Wedge must leave a simple material polygon')
    model=copy.deepcopy(g)
    model['layers'][layer_id-1]['source_polygon']=s['polygon']
    model['layers'][layer_id-1]['point_ids']=None
    model['layers'][layer_id-1]['polygon']=list(remainder.exterior.coords)
    new=copy.deepcopy(s)
    new.update(id=len(g['layers'])+1,source_layer=layer_id,point_ids=None,polygon=list(wedge.exterior.coords))
    model['layers'].append(new)
    model['audit']=audit_geometry(model)
    model['notes'].append('A conforming computational wedge subdivides one physical layer; strength and total unit weights are identical.')
    mesh=mesh_ground(model,max_area)
    indices=[e for e,attr in enumerate(mesh['attributes']) if mesh['parts'][attr-1]['layer']==new['id']]
    beta=math.atan(slope-h/(stop_x-start_x))
    vx=-math.cos(beta)-tan_phi*math.sin(beta)
    vy=-math.sin(beta)+tan_phi*math.cos(beta)
    if vy>=0:raise ValueError('Mechanism must have positive gravitational work')
    proof=dict(type='kinematic upper bound for '+flow,flow=flow,factor=factor,physical_layer=layer_id,
               effective_friction_rad=math.atan(tan_phi),
               material_c=s['cohesion'],phi_deg=s['phi'],wedge=list(wedge.exterior.coords),
               moving_elements_zero_based=indices,velocity_direction=[vx,vy],wedge_area=wedge.area,
               free_face_limit=math.tan(math.radians(s['phi']))*(math.sqrt(1/slope**2-1) if flow=='DAVIS_ZERO_PSI' and slope<1 else 0 if flow=='DAVIS_ZERO_PSI' else 1/slope),
               result_interpretation='A passing native q8 audit of zero dissipation and positive reference work proves Fs <= the requested factor. It does not prove a matching lower bound.')
    return model,mesh,proof


def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('workbook',type=Path)
    p.add_argument('--out',required=True,type=Path)
    p.add_argument('--layer',required=True,type=int)
    p.add_argument('--x',required=True,nargs=2,type=float)
    p.add_argument('--fs',required=True,type=float)
    p.add_argument('--mesh-area',type=float,default=40)
    p.add_argument('--flow',choices=['DAVIS_ZERO_PSI','ASSOCIATED'],default='DAVIS_ZERO_PSI')
    a=p.parse_args()
    original=read_ground(a.workbook)
    g,m,proof=witness_case(original,layer_id=a.layer,start_x=a.x[0],stop_x=a.x[1],factor=a.fs,max_area=a.mesh_area,flow=a.flow)
    export(g,m,a.out,flow=a.flow)
    write_json(a.out/'original_ground.json',original)
    write_json(a.out/'witness.json',proof)
    indices=set(proof['moving_elements_zero_based'])
    (a.out/'witness.dat').write_text(','.join(map(str,[len(m['triangles']),*proof['velocity_direction'],proof['effective_friction_rad']]))+'\n'+
        '\n'.join('1' if e in indices else '0' for e in range(len(m['triangles'])))+'\n',encoding='ascii')
    write_case_manifest(a.out)
    print(json.dumps(dict(factor=a.fs,limit=proof['free_face_limit'],elements=len(m['triangles']),moving=len(indices))))


if __name__=='__main__':main()
