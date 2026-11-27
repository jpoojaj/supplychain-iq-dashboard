import pandas as pd, numpy as np
df=pd.read_csv('data/DataCoSupplyChainDataset.csv',encoding='latin-1')
df['OrderDate']=pd.to_datetime(df['order date (DateOrders)'],format='%m/%d/%Y %H:%M')
df['ShipDate']=pd.to_datetime(df['shipping date (DateOrders)'],format='%m/%d/%Y %H:%M')
d=pd.DataFrame({
'Order Id':df['Order Id'],'Order Date':df['OrderDate'].dt.normalize(),
'Year':df['OrderDate'].dt.year.astype(str),'Year-Month':df['OrderDate'].dt.strftime('%Y-%m'),
'Shipping Mode':df['Shipping Mode'],'Delivery Status':df['Delivery Status'],
'Late Flag':df['Late_delivery_risk'],'Days Real':df['Days for shipping (real)'],'Days Scheduled':df['Days for shipment (scheduled)'],
'Delay Days':df['Days for shipping (real)']-df['Days for shipment (scheduled)'],
'Market':df['Market'],'Region':df['Order Region'],'Category':df['Category Name'],'Department':df['Department Name'],
'Segment':df['Customer Segment'],'Sales':df['Sales'].round(2),'Profit':df['Order Profit Per Order'].round(2),
'Quantity':df['Order Item Quantity'],'Discount Rate':df['Order Item Discount Rate'],'Payment Type':df['Type'],'Order Status':df['Order Status'],
'Product':df['Product Name'].str.strip()})
d.to_pickle('d.pkl')
print(d['Year-Month'].min(),d['Year-Month'].max(), d['Year'].value_counts().sort_index().to_dict())
print(d.groupby('Days Scheduled')['Late Flag'].agg(['mean','size']))
print(d.groupby(['Shipping Mode','Days Scheduled'])['Late Flag'].agg(['mean','size']))
print(d.groupby('Region')['Late Flag'].agg(['mean','size']).sort_values('mean'))
print(d.groupby('Category')[['Profit','Sales']].sum().assign(m=lambda x:x.Profit/x.Sales).sort_values('Profit',ascending=False).head(8))
print(d.groupby('Delivery Status')['Late Flag'].mean())
print(d['Profit'].lt(0).mean(), d['Profit'].sum(), d['Sales'].sum(), d['Order Id'].nunique())
print(d.groupby('Order Status').size())
