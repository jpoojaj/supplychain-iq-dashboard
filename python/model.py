import pandas as pd, numpy as np, json
from sklearn.ensemble import HistGradientBoostingClassifier
from sklearn.model_selection import train_test_split
from sklearn.metrics import roc_auc_score, accuracy_score, precision_score, recall_score, f1_score
from sklearn.inspection import permutation_importance
d=pd.read_pickle('d.pkl')
raw=pd.read_csv('data/DataCoSupplyChainDataset.csv',encoding='latin-1',usecols=['order date (DateOrders)'])
dt=pd.to_datetime(raw['order date (DateOrders)'],format='%m/%d/%Y %H:%M')
X=pd.DataFrame({'Shipping Mode':d['Shipping Mode'],'Scheduled Days':d['Days Scheduled'],'Region':d['Region'],'Market':d['Market'],
'Category':d['Category'],'Segment':d['Segment'],'Quantity':d['Quantity'],'Discount Rate':d['Discount Rate'],'Sales':d['Sales'],
'Order Month':dt.dt.month,'Order Weekday':dt.dt.dayofweek,'Order Hour':dt.dt.hour,'Payment Type':d['Payment Type']})
cats=['Shipping Mode','Region','Market','Category','Segment','Payment Type']
for c in cats: X[c]=X[c].astype('category')
y=d['Late Flag']
Xtr,Xte,ytr,yte,itr,ite=train_test_split(X,y,d.index,test_size=0.25,random_state=42,stratify=y)
m=HistGradientBoostingClassifier(max_iter=200,learning_rate=0.08,categorical_features='from_dtype',random_state=42).fit(Xtr,ytr)
p=m.predict_proba(Xte)[:,1]; pr=(p>=0.5).astype(int)
res=dict(auc=roc_auc_score(yte,p),acc=accuracy_score(yte,pr),prec=precision_score(yte,pr),rec=recall_score(yte,pr),f1=f1_score(yte,pr),base=float(y.mean()),n_train=len(Xtr),n_test=len(Xte))
print(res)
imp=permutation_importance(m,Xte.sample(20000,random_state=1),yte.loc[Xte.sample(20000,random_state=1).index],scoring='roc_auc',n_repeats=3,random_state=1)
fi=sorted(zip(X.columns,imp.importances_mean),key=lambda t:-t[1]); print(fi)
# score all
d['Risk Prob']=m.predict_proba(X)[:,1]
d['Risk Value']=d['Risk Prob']*d['Sales']
d.to_pickle('d2.pkl')
# order-level top risk
o=d.groupby('Order Id').agg(date=('Order Date','first'),mode=('Shipping Mode','first'),region=('Region','first'),market=('Market','first'),items=('Order Id','size'),sales=('Sales','sum'),profit=('Profit','sum'),prob=('Risk Prob','max'),sched=('Days Scheduled','first'),late=('Late Flag','max'),status=('Order Status','first'))
o['score']=o['prob']*o['sales']
top=o.sort_values('score',ascending=False).head(25).reset_index()
print(top.head(8))
json.dump(dict(res=res,fi=fi),open('model.json','w'))
top.to_pickle('top.pkl')
# AUC for mode-only baseline
print('mode-only auc',roc_auc_score(y,d.groupby('Shipping Mode')['Late Flag'].transform('mean')))
