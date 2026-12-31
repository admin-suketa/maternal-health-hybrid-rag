"""Counts (a) answers that passed a relevant chunk but still say information is missing, and (b) citations [n] that point to a passed chunk.
Usage: python answer_citation_check.py <results workbook with Generation and Qrels sheets>"""
import sys, re, openpyxl
wb = openpyxl.load_workbook(sys.argv[1], data_only=True)
rel = {}
for r in wb['Qrels'].iter_rows(min_row=4, values_only=True):
    if r[0] and r[1] and r[2] == 1 and not str(r[0]).startswith('EX'):
        rel.setdefault(r[0], set()).add(r[1])
MISS = re.compile(r"(do(es)? not contain|not contain any|cannot answer|can(no|')t be answered|no (specific )?information|not (provided|mentioned|specified|available|addressed)|insufficient|not enough information)", re.I)
n_rel = n_miss = n_cit = n_ok = n_ans_cit = 0
rows = []
for r in wb['Generation'].iter_rows(min_row=3, max_row=52, values_only=True):
    q, ans, ids = r[0], str(r[7] or ''), [x.strip() for x in str(r[8] or '').split(',') if x.strip()]
    has_rel = bool(set(ids) & rel.get(q, set()))
    miss = bool(MISS.search(ans))
    cites = [int(x) for x in re.findall(r'\[(\d+)\]', ans)]
    ok = [c for c in cites if 1 <= c <= len(ids)]
    n_cit += len(cites); n_ok += len(ok)
    if has_rel:
        n_rel += 1
        if miss: n_miss += 1; rows.append(q)
print('answers with a relevant chunk passed:', n_rel)
print('of these, answer says information is missing:', n_miss, rows)
print('citations:', n_cit, 'pointing to a passed chunk:', n_ok, f'({100*n_ok/max(n_cit,1):.1f}%)')
