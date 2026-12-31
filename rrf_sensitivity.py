"""RRF-constant sensitivity: fuses the stored dense and BM25 top-50 lists with k = 10, 30, 60, 100 and scores them against the pooled labels (Qrels).
Usage: python rrf_sensitivity.py <results workbook with Dense_Top50, BM25_Top50, Hybrid_Top50 and Qrels sheets>"""
import math,collections
from openpyxl import load_workbook
W=load_workbook(__import__("sys").argv[1],data_only=True)
def lists(n):
    d=collections.defaultdict(list)
    for r in W[n].iter_rows(min_row=2,values_only=True):
        if r[0]:d[r[0]].append((int(r[1]),r[2],int(r[6]) if r[6] not in(None,"") else 0))
    return d
D,B,H=lists("Dense_Top50"),lists("BM25_Top50"),lists("Hybrid_Top50")
rel={};R=collections.Counter()
for r in W["Qrels"].iter_rows(min_row=4,values_only=True):
    if r[0] and str(r[0]).startswith("Q") and r[1]:
        rel[(r[0],r[1])]=int(r[2]);R[r[0]]+=int(r[2])
def metrics(q,ranked):
    n=R[q];rels=[rel.get((q,c),0) for c in ranked]
    p5=sum(rels[:5])/5;r5=sum(rels[:5])/n
    dcg=sum(x/math.log2(i+2) for i,x in enumerate(rels[:5]));idcg=sum(1/math.log2(i+2) for i in range(min(5,n)))
    mrr=next((1/(i+1) for i,x in enumerate(rels[:10]) if x),0)
    return p5,r5,dcg/idcg,mrr,1.0 if sum(rels[:5]) else 0.0
def fuse(q,k):
    s=collections.defaultdict(float)
    for L in (D[q],B[q]):
        for rk,c,_ in L:s[c]+=1/(k+rk)
    return [c for c,_ in sorted(s.items(),key=lambda x:-x[1])][:50]
qs=sorted(q for q in R if R[q]>0);print(len(qs),"queries")
def run(f):
    m=[metrics(q,f(q)) for q in qs];return [sum(x[i] for x in m)/len(m) for i in range(5)]
print("sheet hybrid  ",[round(v,3) for v in run(lambda q:[c for _,c,_ in H[q]])])
print("dense         ",[round(v,3) for v in run(lambda q:[c for _,c,_ in D[q]])])
print("bm25          ",[round(v,3) for v in run(lambda q:[c for _,c,_ in B[q]])])
for k in (10,30,60,100):
    v=run(lambda q:fuse(q,k));cand=sum(len(set(fuse(q,k))&{c for (qq,c),l in rel.items() if qq==q and l}) for q in qs)/sum(R[q] for q in qs)
    print("RRF k=%3d"%k,[round(x,3) for x in v],"cand@50 %.3f"%cand)
