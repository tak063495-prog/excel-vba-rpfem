"""Optional Clarabel backend for the native assembled SOCP, with residual gates.

Only the numerical optimizer is external. Geometry, q8 formulations, strength
reduction and the independent physical audits run in the production VBA code.
"""
import struct
from pathlib import Path
import numpy as np
from scipy import sparse
import clarabel


def polish_equalities(a,b,m,x,*,maxiter=20000):
    """Optional least-norm equality correction; native physical audits still decide.

    This is no optimizer certificate. It can leave the cones and must be
    checked again against every original constraint after correction.
    """
    import time
    from scipy.sparse.linalg import lsmr
    start=time.perf_counter();candidate=np.array(x,dtype=float,copy=True);records=[]
    for _ in range(2):
        residual=b[:m]-a[:m]@candidate
        correction=lsmr(a[:m],residual,atol=1e-15,btol=1e-15,conlim=1e15,maxiter=maxiter)
        candidate+=correction[0]
        error=float(np.max(abs(b[:m]-a[:m]@candidate))) if m else 0.
        records.append(dict(status=int(correction[1]),iterations=int(correction[2]),equality_error=error))
        if error<=1e-14 or time.perf_counter()-start>60:break
    return candidate,dict(method='least-norm equality correction; all cones and physical audits must be rechecked',steps=records,seconds=time.perf_counter()-start)


def solve_export(path,*,polish=False):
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
    x=np.array(solved.x);polish_report=None
    if polish and str(solved.status) in ('Solved','AlmostSolved') and np.isfinite(x).all():
        x,polish_report=polish_equalities(a,b,m,x)
    slack=b-a@x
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
    if polish_report is not None:metrics['equality_polish']=polish_report
    metrics['accepted_numerically']=bool(str(solved.status) in ('Solved','AlmostSolved') and np.isfinite(x).all() and
        eq_error<=1e-7 and cone_error<=1e-7 and solved.r_prim<=1e-7 and solved.r_dual<=1e-7)
    return x,metrics
