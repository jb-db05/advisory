import openpyxl, json, sys, datetime
def num(v):
    if v is None: return None
    if isinstance(v,(int,float)): return float(v)
    if isinstance(v,datetime.datetime): return None
    s=str(v).replace("'","").replace('%','').strip()
    try: return float(s)
    except: return None
wb=openpyxl.load_workbook(sys.argv[1],data_only=True)
out={}
for ws in wb.worksheets:
    rows=list(ws.iter_rows(values_only=True))
    cls=None; pos=[]
    for r in rows[29:]:
        if r[0] and str(r[0]).startswith('CA'): cls=r[0]; continue
        if r[4] is None: continue
        pos.append(dict(cls=cls,qty=num(r[2]),ccy=r[3],name=r[4],w=num(r[5]),mv=num(r[6]),
            pp=num(r[7]),px=num(r[8]),tw_qc=num(r[10]),tw_usd=num(r[11]),fx=num(r[12]),
            upl_usd=num(r[17]),contrib=num(r[20]),isin=r[22],accr=num(r[30]),rating=r[31],
            lastop=str(r[32])[:10] if r[32] else None,yld=num(r[35]),issuer=r[40],cost=num(r[43])))
    out[ws.title.strip()]=pos
json.dump(out,open(sys.argv[2],'w'),indent=1)
for k,p in out.items():
    tot=sum(x['mv'] for x in p); cost=sum(x['cost'] or 0 for x in p)
    print(k,'MV',round(tot),'cost',round(cost),'sumw',round(sum(x['w'] for x in p),2),'contrib',round(sum(x['contrib'] or 0 for x in p),2),'accr',sum(x['accr'] or 0 for x in p))
    by={}
    for x in p: by[x['cls']]=by.get(x['cls'],0)+x['mv']
    print({c:round(v/tot*100,1) for c,v in by.items()})
