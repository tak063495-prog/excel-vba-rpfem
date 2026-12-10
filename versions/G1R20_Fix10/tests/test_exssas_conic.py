"""Independent analytical SOCPs check binary exchange signs and status gates."""
import struct
from pathlib import Path
import sys
import pytest

pytest.importorskip('clarabel')
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'tools/exssas'))
from conic_solver import solve_export


def test_equality_polish_is_least_norm_and_does_not_claim_a_cone_certificate():
    import numpy as np
    from scipy import sparse
    from conic_solver import polish_equalities
    a=sparse.csr_matrix([[1.,1.]])
    original=np.array([.2,.7])
    candidate,report=polish_equalities(a,np.array([1.]),1,original)
    assert original.tolist()==[.2,.7]
    assert candidate==pytest.approx([.25,.75])
    assert report['steps'][-1]['equality_error']<1e-14
    # x>=.3 would still be violated: equality correction cannot certify cones.
    assert candidate[0]<.3


def row(offset,entries):
    return struct.pack('<id',len(entries),offset)+b''.join(struct.pack('<id',i,v) for i,v in entries)


def test_linear_cone_and_objective_scaling(tmp_path):
    p=tmp_path/'simple.conic'
    p.write_bytes(struct.pack('<8siiidd',b'EXSSAS01',1,0,1,10,1)+struct.pack('<i',1)+row(-2,[(0,1)]))
    x,report=solve_export(p)
    assert report['accepted_numerically']
    assert x[0]==pytest.approx(2,abs=1e-7)
    assert report['objective']==pytest.approx(20,abs=1e-6)


def test_polished_candidate_must_pass_the_original_cones(tmp_path,monkeypatch):
    import numpy as np
    import conic_solver
    p=tmp_path/'positive.conic'
    p.write_bytes(struct.pack('<8siiidd',b'EXSSAS01',1,0,1,1,1)+struct.pack('<i',1)+row(-2,[(0,1)]))
    monkeypatch.setattr(conic_solver,'polish_equalities',lambda *args,**kwargs:(np.array([0.]),{}))
    _,report=solve_export(p,polish=True)
    assert report['cone_error']==pytest.approx(2)
    assert not report['accepted_numerically']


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


def test_capacity_above_one_does_not_certify_one_with_fixed_forces(tmp_path):
    # Affine fixed forces can give a feasible interval [2,3], rather than
    # [0,capacity]. A valid capacity=3 field cannot certify load=1.
    cones=struct.pack('<i',1)+row(-2,[(0,1)])+struct.pack('<i',1)+row(3,[(0,-1)])
    capacity=tmp_path/'capacity.conic'
    capacity.write_bytes(struct.pack('<8siiidd',b'EXSSAS01',1,0,2,1,-1)+cones)
    x,report=solve_export(capacity)
    assert report['accepted_numerically'] and x[0]==pytest.approx(3,abs=1e-7)
    fixed=tmp_path/'fixed.conic'
    fixed.write_bytes(struct.pack('<8siiidd',b'EXSSAS01',1,1,2,1,0)+row(1,[(0,1)])+cones)
    _,report=solve_export(fixed)
    assert not report['accepted_numerically']
