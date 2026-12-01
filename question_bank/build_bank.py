import glob,json,csv,re,os
SRC={}
for i in range(1,9): SRC[f'GL{i}']=f'GL Assessment 11+ Multiple Choice Test {i}'
for y in range(2008,2015): SRC[f'MG{y}']=f'Manchester Grammar School {y} Arithmetic Part 1'
import random
DIST={}
for ln in open('data/distractors.txt',encoding='utf-8'):
    if ln.strip() and not ln.startswith('#'):
        p=ln.rstrip(chr(10)).split('|'); DIST[p[0]]=(p[1].split(';;'),p[2] if len(p)>2 else '')
USED={l.split('#')[0].strip() for l in open('data/used.txt',encoding='utf-8') if l.split('#')[0].strip()}
bank=[];problems=[]
for key,name in SRC.items():
    for ln in open(f'data/{key}.txt',encoding='utf-8'):
        if not ln.strip() or ln.startswith('#'): continue
        p=ln.rstrip('\n').split('|')
        if len(p)<5: problems.append((key,ln[:40],'too few fields')); continue
        n,q,opts,ans,dia=p[:5]; note='|'.join(p[5:]).strip()
        o=opts.split(';;') if opts else []
        mc=bool(o)
        if mc and (len(o)!=5 or ans not in 'ABCDE' or len(ans)!=1): problems.append((key,n,'bad mc'))
        if not mc and not ans: problems.append((key,n,'no answer'))
        qd={'id':f'{key}-Q{int(n):02d}','source':name,'number':int(n),'type':'multiple_choice' if mc else 'written',
            'question':q.strip(),'options':dict(zip('ABCDE',o)) if mc else {},'answer':ans.strip(),
            'answer_text':o['ABCDE'.index(ans)] if mc else ans.strip(),'explanation':'',
            'needs_diagram':bool(dia),'diagram_page':dia}
        if note: qd['note']=note
        if not mc:
            d,clean=DIST.get(qd['id'],([],''))
            correct=clean or qd['answer']
            if clean and clean!=qd['answer']: qd['note']=(qd.get('note','')+' Original key: '+qd['answer']+'.').strip()
            allo=d+[correct]
            if len(d)!=4 or len(set(allo))!=5: problems.append((qd['id'],'distractors'))
            random.Random(qd['id']).shuffle(allo)
            qd['options']=dict(zip('ABCDE',allo)); qd['answer']='ABCDE'[allo.index(correct)]; qd['answer_text']=correct
            qd['type']='multiple_choice'; qd['options_source']='generated'
        else: qd['options_source']='original'
        qd['used']=qd['id'] in USED
        # the printed answer key for tests 4 and 7 had no explanations; none of the source files do
        bank.append(qd)
assert USED<={b['id'] for b in bank},'unknown id in used.txt'
ids=[b['id'] for b in bank]; assert len(ids)==len(set(ids))
json.dump(bank,open('question_bank.json','w',encoding='utf-8'),indent=1,ensure_ascii=False)
with open('question_bank.csv','w',encoding='utf-8-sig',newline='') as f:
    w=csv.writer(f); w.writerow(['id','source','number','type','question','A','B','C','D','E','answer','answer_text','needs_diagram','diagram_page','options_source','Used?','note'])
    for b in bank: w.writerow([b['id'],b['source'],b['number'],b['type'],b['question'],*[b['options'].get(k,'') for k in 'ABCDE'],b['answer'],b['answer_text'],b['needs_diagram'],b['diagram_page'],b['options_source'],b['used'],b.get('note','')])
from collections import Counter
print(len(bank),Counter(b['options_source'] for b in bank),Counter(b['source'][:2] for b in bank))
print('used',sum(b['used'] for b in bank));print('diagram',sum(b['needs_diagram'] for b in bank));print('problems',problems)
