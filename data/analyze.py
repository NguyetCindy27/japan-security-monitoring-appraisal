"""Thống kê giá các dịch vụ Otasuketai (chạy: python analyze.py)."""
import statistics as st
from otasuketai_raw import *
def q(v):
    v=sorted(v); n=len(v)
    return dict(n=n,min=v[0],p25=st.quantiles(v,n=4)[0],med=st.median(v),p75=st.quantiles(v,n=4)[2],max=v[-1])
print("NW monthly",q([r[5] for r in NW]))
print("NW at cap 10000:",sum(r[5]==10000 for r in NW),"/",len(NW), " >=9000:",sum(r[5]>=9000 for r in NW))
print("NW initial",q([r[4] for r in NW]))
print("EP per device",q([r[4] for r in EP]))
print("EP at 2000:",sum(r[4]==2000 for r in EP))
print("EP initial",q([r[3] for r in EP]))
print("CB nw",q([r[4] for r in CB]),"\nCB dev",q([r[5] for r in CB]),"\nCB init",q([r[3] for r in CB]))
print("CB cap",q([r[6] for r in CB]))
# Chi phí năm của doanh nghiệp 10, 30 và 50 máy dùng dịch vụ kết hợp Loại 1
def yr(init,m): return init+12*m, 12*m
for pcs in (10,30,50):
    rows=[]
    for r in CB:
        if r[6]>=pcs: rows.append(yr(r[3],r[4]+r[5]*pcs))
    if rows: print(pcs,"PC combined 1loai: n",len(rows),"nam1 med",st.median(a for a,b in rows),"nam2 med",st.median(b for a,b in rows))
for r in C2:
    pcs=r[8] or 50
    m=r[4]+(r[7] or 0)*pcs
    print(r[0],r[1],"devices",pcs,"monthly total",m,"yr1",r[3]+12*m,"per PC/month",round(m/pcs))
