"""Shared activity-factor arithmetic and independent quantile availability.

Bounds are marginal-interval envelopes, not joint distribution quantiles. A
known zero factor has a zero product envelope for any activity; an unavailable
or negative central activity still blocks the accounting contribution.
"""
import numpy as np
import pandas as pd

Q=['P25','P50','P75']


def product(activity,factor):
    """Retain a valid median even when an outer activity bound is invalid.

    Only an exactly zero central factor AND three finite, exactly zero factor
    quantiles justify the zero-envelope rule. Missing factor uncertainty and
    small but nonzero factors never qualify. No negative area is clipped here.
    """
    a,f=activity,factor
    out=dict(Value=np.nan,**{q:np.nan for q in Q})
    if not np.isfinite(a['Value']) or a['Value']<0 or not np.isfinite(f['Value']):return out
    out['Value']=a['Value']*f['Value']
    if np.isfinite(a['P50']) and a['P50']>=0 and np.isfinite(f['P50']):
        out['P50']=a['P50']*f['P50']
    if f['Value']==0. and all(np.isfinite(f[q]) and f[q]==0. for q in Q):
        out.update(P25=0.,P50=0.,P75=0.)
    elif all(np.isfinite(v[q]) for v in [a,f] for q in ['P25','P75']) and a['P25']>=0 and a['P75']>=a['P25']:
        corners=[a[x]*f[y] for x in ['P25','P75'] for y in ['P25','P75']]
        out.update(P25=min(corners),P75=max(corners))
    return out


def annotate_quantiles(frame,prefix=''):
    """Expose missing uncertainty separately from central-value coverage."""
    cols=[prefix+q for q in Q]
    if frame.empty or not set(cols+['Data_Type'])<=set(frame):return
    finite=np.isfinite(frame[cols].apply(pd.to_numeric,errors='coerce').to_numpy(dtype=float))
    mask=(~finite*np.array([1,2,4])).sum(axis=1)
    labels={bits:('Complete P25/P50/P75' if bits==0 else 'Unavailable: missing '+', '.join(q for i,q in enumerate(Q) if bits&(1<<i))) for bits in range(8)}
    frame['Quantile_Coverage_Status']=[labels[int(bits)] for bits in mask]
    frame.loc[frame.Data_Type.eq('historical'),'Quantile_Coverage_Status']='Not applicable (historical)'
