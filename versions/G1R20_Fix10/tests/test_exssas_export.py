import json
from pathlib import Path
import sys
import pytest

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'tools/exssas'))
from exssas_ground import audit_geometry,mesh_ground,read_ground
from export_model import export,verify_case
from free_face_witness import witness_case
from test_exssas_ground import source


def test_case_files_are_bound_and_mixups_rejected(source,tmp_path):
    path,_,_=source;g=read_ground(path);out=tmp_path/'case'
    export(g,mesh_ground(g,.5),out)
    assert verify_case(out)['input_workbook_sha256']==g['source']['sha256']
    (out/'pressure.dat').write_bytes((out/'pressure.dat').read_bytes()+b'0\n')
    with pytest.raises(ValueError,match='changed or mixed'):verify_case(out)


def test_wedge_subdivision_keeps_the_same_physical_material(tmp_path):
    g=dict(kh=0,gamma_water=10,ground=[[0,0],[2,1]],water=[[0,-2.5],[2,-2.5]],loads=[],source={'name':'synthetic'},notes=[],
           layers=[dict(id=1,polygon=[[0,-2],[2,-2],[2,1],[0,0],[0,-2]],cohesion=0,phi=30,gamma_t=18,gamma_sat=20)])
    g['audit']=audit_geometry(g);before=json.dumps(g,sort_keys=True)
    model,mesh,proof=witness_case(g,layer_id=1,start_x=.25,stop_x=1.75,factor=1.2,max_area=.5,flow='ASSOCIATED')
    assert json.dumps(g,sort_keys=True)==before
    assert model['audit']['area']==pytest.approx(g['audit']['area'])
    assert proof['moving_elements_zero_based']
    out=tmp_path/'wedge';export(model,mesh,out)
    assert int((out/'ground.dat').read_text().splitlines()[0].split(',')[2])==1
    with pytest.raises(ValueError,match='below'):
        witness_case(g,layer_id=1,start_x=.25,stop_x=1.75,factor=1.1,max_area=.5,flow='ASSOCIATED')
    _,_,zero=witness_case(g,layer_id=1,start_x=.25,stop_x=1.75,factor=1.01,max_area=.5)
    assert zero['flow']=='DAVIS_ZERO_PSI'
    assert zero['free_face_limit']==pytest.approx(1)
    assert zero['velocity_direction'][1]<0
