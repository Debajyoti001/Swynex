import pandas as pd, openpyxl, csv, sys
sys.path.insert(0,'scripts'); from build import build
src='input/retail-sales-raw.csv'
d=pd.read_csv(src)
def summ(f): 
    w=openpyxl.load_workbook(f,data_only=True)['Summary']; return {r[0]:r[1] for r in w.iter_rows(values_only=True) if r[0]}
# independent pandas calculation
x=d.drop_duplicates(); x=x[pd.to_datetime(x.date,errors='coerce').notna()&x.unit_price.notna()]; k=x[x.returned==0]
es=(k.quantity*k.unit_price).sum(); ep=es-(k.quantity*k.unit_cost).sum()
base=summ('output/sales-margin-analysis.xlsx')
i=k.index[0]; row=d.loc[i]; amt=row.quantity*row.unit_price
def variant(name,col,val):
    v=pd.read_csv(src,dtype=str,keep_default_na=False)
    v.loc[(v==v.loc[i]).all(axis=1),col]=val
    v.to_csv(f'validation/{name}.csv',index=False); build(f'validation/{name}.csv',f'validation/{name}.xlsx'); return summ(f'validation/{name}.xlsx')
a=variant('T02-missing-price','unit_price','')
pd.read_csv(src,nrows=0).to_csv('validation/T02b-empty.csv',index=False); build('validation/T02b-empty.csv','validation/T02b-empty.xlsx'); e=summ('validation/T02b-empty.xlsx')
b=variant('T03-negative-quantity','quantity','-5')
res=[]
def add(t,name,exp,obs,ev): res.append([t,name,exp,obs,'PASS' if exp==obs else 'FAIL',ev])
add('T01','Normal input',f'valid=483; net_sales={es:.2f}; gross_profit={ep:.2f}',f"valid={base['Valid']}; net_sales={base['Net sales']:.2f}; gross_profit={base['Gross profit']:.2f}",'Excel formulas vs separate pandas calculation; output/sales-margin-analysis.xlsx')
add('T02','Missing price',f"missing_price={base['Missing price']+1}; net_sales={es-amt:.2f}",f"missing_price={a['Missing price']}; net_sales={a['Net sales']:.2f}",f'Price blanked for {row.order_id}; validation/T02-missing-price.xlsx')
add('T02b','Empty input','input_rows=0; net_sales=0; margin=N/A',f"input_rows={e['Input rows']}; net_sales={e['Net sales']:.0f}; margin={e['Gross margin %']}",'validation/T02b-empty.xlsx')
add('T03','Constraint violation (quantity -5)',f"violations=1; net_sales={es-amt:.2f}",f"violations={b['Constraint violation']}; net_sales={b['Net sales']:.2f}",f'Quantity changed for {row.order_id}; validation/T03-negative-quantity.xlsx')
with open('validation/validation-results.csv','w',newline='') as f:
    w=csv.writer(f); w.writerow('test_id,test_case,expected,observed,pass_fail,evidence'.split(',')); w.writerows(res)
