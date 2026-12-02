import openpyxl, math
def load(p):
    wb=openpyxl.load_workbook(p,read_only=True,data_only=True)
    out={}
    for n in ['Dashboard','Lista de Cobrança','Acompanhamento']:
        out[n]=[r for r in wb[n].iter_rows(values_only=True)]
    return out
a=load('/tmp/lt2/light.xlsx'); b=load('/tmp/lt2/light_rc.xlsx')
for n in a:
    diff=0; tot=0; ex=[]
    for i,(ra,rb) in enumerate(zip(a[n],b[n])):
        for j,(x,y) in enumerate(zip(ra,rb)):
            tot+=1
            ok = (x==y) or (isinstance(x,(int,float)) and isinstance(y,(int,float)) and abs(x-y)<=1e-6*max(1,abs(x))) or (x in (None,'') and y in (None,''))
            if not ok:
                diff+=1
                if len(ex)<12: ex.append((i+1,j+1,x,y))
    print(n,len(a[n]),len(b[n]),'cells',tot,'diff',diff); print(ex)
d=b['Dashboard']
for r in d[3:6]: print([v for v in r if v is not None])
for r in d[8:16]: print(r[1:7])
for r in d[70:94]: print([v for v in r[1:7]])
