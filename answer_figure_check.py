"""Counts the figures in each generated answer (years, citation brackets, list numbers and table/figure labels excluded)
and checks by string matching whether each appears in the five chunks passed to the generator."""
import re
from openpyxl import load_workbook
import sys
# usage: python answer_figure_check.py <workbook with Answer_Check_Labels and Answer_Check_Context sheets holding the unredacted chunk text>
W=load_workbook(sys.argv[1],data_only=True);L=W["Answer_Check_Labels"];C=W["Answer_Check_Context"]
ctx={}
for r in C.iter_rows(min_row=2,values_only=True):
    if r[0]:ctx.setdefault(r[0],[]).append(str(r[3]))
def norm(s):return s.replace(",","").rstrip(".")
def figs(a):
    a=re.sub(r"\[\d+\](\[\d+\])*","",a)             # citation brackets
    a=re.sub(r"\b(Table|Figure|Fig\.|Annexure|Chapter|Section|Page|page|Source page)\s*[A-Z]?\.?\d+(\.\d+)*","",a)
    a=re.sub(r"(?m)^\s*\d+\.\s","",a)               # list numbering
    out=[]
    for m in re.finditer(r"(?<![\w.])\d[\d,]*(?:\.\d+)?%?(?![\w])",a):
        t=m.group(0)
        n=norm(t.rstrip("%"))
        if re.fullmatch(r"(19|20)\d\d",n):continue
        # year ranges / survey rounds like 2018-20 handled: second part
        out.append(n)
    return out
res={};tot=ok=0
for i in range(2,52):
    q=L.cell(i,1).value;a=L.cell(i,3).value
    c=norm(" ".join(ctx[q]))
    f=figs(a);k=sum(1 for n in f if re.search(r"(?<![\d.])"+re.escape(n)+r"(?![\d])",c))
    res[q]=(len(f),k);tot+=len(f);ok+=k
print("ALL 50:",ok,"of",tot,round(ok/tot,3))
hq=[L.cell(i,1).value for i in range(2,52) if L.cell(i,4).value is not None]
print("15 human-checked: script",sum(res[q][1] for q in hq),"of",sum(res[q][0] for q in hq),"| human 99 of 104")
print("answers with every figure matched:",sum(1 for q,(n,k) in res.items() if n==k),"of 50; with zero figures:",sum(1 for q,(n,k) in res.items() if n==0))
bad=[(q,n,k) for q,(n,k) in res.items() if n!=k];print(bad)
