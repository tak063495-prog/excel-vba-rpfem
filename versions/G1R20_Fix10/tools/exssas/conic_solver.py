"""Optional Clarabel backend for the native assembled SOCP, with residual gates.

Only the numerical optimizer is external. Geometry, q8 formulations, strength
reduction and the independent physical audits run in the production VBA code.
"""
import struct
from pathlib import Path
import numpy as np
from scipy import sparse
import clarabel


def solve_export(path):
    data = memoryview(Path(path).read_bytes())
    pos = 0
    def read(fmt):
        nonlocal pos
        value = struct.unpack_from('<'+fmt, data, pos)
        pos += struct.calcsize('<'+fmt)
        return value[0] if len(value)==1 else value
    if read('8s') != b'EXSSAS01':
        raise ValueError('Invalid native SOCP header')
    n,m,ncones,scale = read('iiid')
    q = np.array([read('d') for _ in range(n)])
    rows,cols,vals,rhs = [],[],[],[]
    cones = [clarabel.ZeroConeT(m)]
    def row(sign):
        count,offset = read('id')
        if count < 0 or count > n:
            raise ValueError('Invalid sparse row length')
        rid = len(rhs); rhs.append(offset)
        for _ in range(count):
            col,value = read('id')
            if not 0 <= col < n:
                raise ValueError('Invalid sparse column')
            if value:
                rows.append(rid);cols.append(col);vals.append(sign*value)
    for _ in range(m):row(1)
    cone_ranges=[]
    for _ in range(ncones):
        dim = read('i'); start=len(rhs)
        if dim not in (1,3):raise ValueError('Unsupported cone dimension')
        cones.append(clarabel.NonnegativeConeT(1) if dim==1 else clarabel.SecondOrderConeT(3))
        for _ in range(dim):row(-1)
        cone_ranges.append((start,dim))
    if pos != len(data):raise ValueError('Trailing native SOCP data')
    a=sparse.csc_matrix((vals,(rows,cols)),shape=(len(rhs),n)); b=np.array(rhs)
    if not np.isfinite(a.data).all() or not np.isfinite(b).all() or not np.isfinite(q).all():
        raise ValueError('Nonfinite native SOCP')
    settings=clarabel.DefaultSettings()
    settings.verbose=False;settings.max_iter=250
    settings.tol_gap_abs=1e-8;settings.tol_gap_rel=1e-8;settings.tol_feas=1e-9
    solved=clarabel.DefaultSolver(sparse.csc_matrix((n,n)),q,a,b,cones,settings).solve()
    x=np.array(solved.x); slack=b-a@x
    eq_error=float(np.max(abs(slack[:m]))) if m else 0.
    cone_error=0.
    for start,dim in cone_ranges:
        s=slack[start:start+dim]
        error=-s[0] if dim==1 else np.linalg.norm(s[1:])-s[0]
        cone_error=max(cone_error,float(error))
    metrics=dict(solver='clarabel',version=clarabel.__version__,status=str(solved.status),
                 variables=n,equalities=m,cones=ncones,objective=float(q@x*scale),
                 equality_error=eq_error,cone_error=cone_error,
                 primal_residual=solved.r_prim,dual_residual=solved.r_dual,iterations=solved.iterations)
    metrics['accepted_numerically']=bool(str(solved.status) in ('Solved','AlmostSolved') and np.isfinite(x).all() and
        eq_error<=1e-7 and cone_error<=1e-7 and solved.r_prim<=1e-7 and solved.r_dual<=1e-7)
    return x,metrics
