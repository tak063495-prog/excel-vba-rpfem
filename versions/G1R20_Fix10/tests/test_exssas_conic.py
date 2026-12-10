"""Independent analytical SOCPs check binary exchange signs and status gates."""
import struct
from pathlib import Path
import sys
import pytest

pytest.importorskip('clarabel')
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'tools/exssas'))
from conic_solver import solve_export


def row(offset,entries):
    return struct.pack('<id',len(entries),offset)+b''.join(struct.pack('<id',i,v) for i,v in entries)


def test_linear_cone_and_objective_scaling(tmp_path):
    p=tmp_path/'simple.conic'
    p.write_bytes(struct.pack('<8siiidd',b'EXSSAS01',1,0,1,10,1)+struct.pack('<i',1)+row(-2,[(0,1)]))
    x,report=solve_export(p)
    assert report['accepted_numerically']
    assert x[0]==pytest.approx(2,abs=1e-7)
    assert report['objective']==pytest.approx(20,abs=1e-6)


def test_second_order_cone_has_known_five_unit_norm(tmp_path):
    p=tmp_path/'norm.conic'
    p.write_bytes(struct.pack('<8siiidd',b'EXSSAS01',1,0,1,1,1)+struct.pack('<i',3)+row(0,[(0,1)])+row(3,[])+row(4,[]))
    x,report=solve_export(p)
    assert report['accepted_numerically']
    assert x[0]==pytest.approx(5,abs=1e-7)


def test_optimizer_infeasibility_is_not_an_accepted_field(tmp_path):
    p=tmp_path/'infeasible.conic'
    p.write_bytes(struct.pack('<8siiidd',b'EXSSAS01',1,1,1,1,1)+row(0,[(0,1)])+struct.pack('<i',1)+row(-2,[(0,1)]))
    _,report=solve_export(p)
    assert not report['accepted_numerically']
