import json,sys,re
P=json.load(open(sys.argv[1]))
AC={'CA0':'Cash','CA1':'Money market (fiduciary)','CA2':'Fixed income','CA4':'Equities','CA10':'Structured products','CA5':'Commodities'}
REG={ # keyword -> region
'CURRENT ACCOUNT':'Cash','INCOME TO BE':'Cash','Fid.':'Cash',
'EQUINIX':'North America','PHILIP':'North America','META':'North America','AIRBNB':'North America','NOVARTIS':'Europe','NVIDIA':'North America',
'TORONTO':'North America','ENBRIDGE':'North America','5.14% JPMORGAN':'North America','AXA IM US':'North America','AXIOM':'Europe',
'BNY':'Global','LEADENHALL':'Global','NB EM':'Emerging markets','STORM':'Europe',
'ALPHABET':'North America','AMAZON':'North America','DECALIA':'Global','INVESCO EM':'Emerging markets','EQQQ':'North America',
'CORE S&P500':'North America','FTSE UK':'Europe','E/MKT':'Emerging markets','MSCI WD':'Global','SWISS DIV':'Europe','EM IMI':'Emerging markets',
'SEMICON':'Global','JP MORGAN CHASE':'North America','JPM EUZ':'Europe','LINDE':'North America','MICROSOFT':'North America','POLAR':'Global',
'ARISTOCRT':'North America','MSCI JPN':'Japan','VANGUARD':'North America','EQUAL WEIGHT':'North America',
'KO-NESN':'Global','NKY-SX5E':'Global','GS-UBSG':'Global','SAF-AIR':'Europe','INVESCO BLMBRG':'Global','WISDOMTREE':'Global'}
SEC={'ALPHABET':'Communication services','AMAZON':'Consumer discretionary','JP MORGAN CHASE':'Financials','LINDE':'Materials','MICROSOFT':'Information technology',
'SEMICON':'Information technology','POLAR':'Health care','EQQQ':'Nasdaq-100 (tech-heavy index)','FTSE UK':'Dividend strategies','SWISS DIV':'Dividend strategies','ARISTOCRT':'Dividend strategies',
'DECALIA':'Active / multi-sector','INVESCO EM':'Broad market index & active','CORE S&P500':'Broad market index & active','E/MKT':'Broad market index & active','MSCI WD':'Broad market index & active','EM IMI':'Broad market index & active','JPM EUZ':'Broad market index & active','MSCI JPN':'Broad market index & active','VANGUARD':'Broad market index & active','EQUAL WEIGHT':'Broad market index & active'}
BSEC={'EQUINIX':'Real estate (data centres)','PHILIP':'Consumer staples','META':'Communication services','AIRBNB':'Consumer discretionary','NOVARTIS':'Health care','NVIDIA':'Information technology','TORONTO':'Financials','ENBRIDGE':'Energy','5.14% JPMORGAN':'Financials'}
def look(d,n):
    for k,v in d.items():
        if k in n: return v
    return None
def coupon(x):
    n=x['name']
    if x['cls']=='CA1': return 3.35
    if x['cls']=='CA2':
        m=re.match(r'([\d.]+)%',n); return float(m.group(1)) if m else None
    if x['cls']=='CA10':
        m=re.search(r'AC ([\d.]+)%',n); return float(m.group(1))
    return None
res={}
for acct,pos in P.items():
    tot=sum(x['mv'] for x in pos)
    for x in pos:
        x['ac']=AC[x['cls']]; x['region']=look(REG,x['name']); x['sector']=look(SEC,x['name']) if x['cls']=='CA4' else None
        x['bsector']=look(BSEC,x['name']); c=coupon(x); x['cpn']=c
        x['inc']= (x['qty']*c/100) if c and x['cls'] in('CA1','CA2','CA10') and x['name'][0].isdigit() or (c and x['cls']=='CA10') else None
        if x['cls']=='CA1': x['inc']=x['mv']*c/100
        assert x['region'], x['name']
    res[acct]=pos
json.dump(res,open(sys.argv[2],'w'),indent=1)
def agg(pos,key):
    tot=sum(x['mv'] for x in pos);d={}
    for x in pos:
        k=x[key]
        if k: d[k]=d.get(k,0)+x['mv']
    return {k:(round(v),round(v/tot*100,1)) for k,v in sorted(d.items(),key=lambda a:-a[1])}
allp=[x for p in res.values() for x in p]
for name,pos in list(res.items())+[('COMBINED',allp)]:
    tot=sum(x['mv'] for x in pos); cost=sum(x['cost'] for x in pos)
    inc=sum(x['inc'] or 0 for x in pos)
    print('\n###',name,'MV',round(tot),'cost',round(cost),'diff',round(tot-cost),round((tot/cost-1)*100,2),'%')
    print(' AC',agg(pos,'ac')); print(' REG',agg(pos,'region'))
    eq=[x for x in pos if x['cls']=='CA4']; print(' EQSEC',agg(eq,'sector'))
    print(' CCY',agg(pos,'ccy'))
    for c in ['CA1','CA2','CA10']:
        print('  inc',c,round(sum(x['inc'] or 0 for x in pos if x['cls']==c)))
    print(' contractual income p.a.',round(inc),round(inc/tot*100,2),'% ; per month',round(inc/12))
    fi=[x for x in pos if x['cls']=='CA2' and x['yld']]
    print(' direct bonds avg YTM', round(sum(x['yld']*x['mv'] for x in fi)/sum(x['mv'] for x in fi),2), 'accrued',sum(x['accr'] or 0 for x in pos))
    for c in AC:
        s=[x for x in pos if x['cls']==c]; 
        print('  cls',c,'MV',round(sum(x['mv'] for x in s)),'P/L vs cost',round(sum(x['mv']-x['cost'] for x in s)))
pos=list(res.values())[0]
s=sorted(pos,key=lambda x:x['tw_usd'])
print('\nperf ranking (first portfolio, TW USD %):')
for x in s: print(f"{x['tw_usd']:7.2f} {x['contrib'] or 0:6.2f} {x['cls']:5} {x['lastop']} {x['name']}")
