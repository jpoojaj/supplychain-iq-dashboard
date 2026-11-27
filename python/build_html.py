import pandas as pd, json
d=pd.read_pickle('d2.pkl'); top=pd.read_pickle('top.pkl'); mj=json.load(open('model.json'))
d['adv']=(d['Delivery Status']=='Advance shipping').astype(int); d['ont']=(d['Delivery Status']=='Shipping on time').astype(int); d['can']=(d['Delivery Status']=='Shipping canceled').astype(int)
d['loss']=(d['Profit']<0).astype(int); d['hi']=(d['Risk Prob']>=.75).astype(int)
mk=sorted(d.Market.unique()); md=['Same Day','First Class','Second Class','Standard Class']; yrs=sorted(d.Year.unique())
rg=sorted(d.Region.unique()); cats=sorted(d.Category.unique()); yms=sorted(d['Year-Month'].unique())
A=d.groupby(['Year-Month','Market','Region','Shipping Mode']).agg(n=('Sales','size'),l=('Late Flag','sum'),s=('Sales','sum'),p=('Profit','sum'),r=('Days Real','sum'),c=('Days Scheduled','sum'),a=('adv','sum'),o=('ont','sum'),x=('can','sum'),ls=('loss','sum'),h=('hi','sum'),od=('First' if 'First' in d else 'Sales','size')).reset_index()
A=A.drop(columns='od')
ia=[[yms.index(r['Year-Month']),mk.index(r.Market),rg.index(r.Region),md.index(r['Shipping Mode']),int(r.n),int(r.l),round(r.s),round(r.p),int(r.r),int(r.c),int(r.a),int(r.o),int(r.x),int(r.ls),int(r.h)] for _,r in A.iterrows()]
B=d.groupby(['Year','Market','Shipping Mode','Category']).agg(n=('Sales','size'),l=('Late Flag','sum'),s=('Sales','sum'),p=('Profit','sum')).reset_index()
ib=[[yrs.index(r.Year),mk.index(r.Market),md.index(r['Shipping Mode']),cats.index(r.Category),int(r.n),int(r.l),round(r.s),round(r.p)] for _,r in B.iterrows()]
# heatmap global
H=[[round(float(d[(d.Region==g)&(d['Shipping Mode']==m)]['Late Flag'].mean()),3) for m in md] for g in rg]
T=[[int(t._1),t.date.strftime('%Y-%m-%d'),t.mode,t.region,round(t.sales),round(t.prob,3),round(t.score),int(t.late)] for t in top.head(10).itertuples()]
res=mj['res']; fi=[[a,round(max(b,0),4)] for a,b in mj['fi'][:6]]
data=dict(mk=mk,md=md,yrs=yrs,rg=rg,cats=cats,yms=yms,A=ia,B=ib,H=H,T=T,res={k:round(v,4) if isinstance(v,float) else v for k,v in res.items()},fi=fi)
html=open('tpl.html').read().replace('/*DATA*/',json.dumps(data,separators=(',',':')))
open('/mnt/user-data/outputs/SupplyChain_IQ_Dashboard.html','w').write(html)
print(len(html)//1024,'KB',len(ia),len(ib))
