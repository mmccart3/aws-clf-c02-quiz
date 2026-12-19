import openpyxl, json, re, random, collections, sys
random.seed(7)
wb = openpyxl.load_workbook('data/question-bank.xlsx')
ov = [r for r in wb['Overview'].iter_rows(min_row=5, values_only=True) if r[0]]
fam_services = {r[0]: r[2] for r in ov}
rows = [r for r in wb['All Questions'].iter_rows(min_row=2, values_only=True) if r[0]]
fams = list(dict.fromkeys(r[0] for r in rows))
print(len(rows), fams, file=sys.stderr)

def clean(s): return re.sub(r'\s+', ' ', str(s)).strip()
def cap(s): s = clean(s); return s[0].upper()+s[1:] if s else s

# dedupe exact repeats of the same question
seen=set(); uniq=[]
for r in rows:
    k=(r[0],clean(r[3]),clean(r[9]))
    if k in seen: continue
    seen.add(k); uniq.append(r)
print('removed exact duplicates:', len(rows)-len(uniq), file=sys.stderr)

# service pools per family
pool = collections.defaultdict(set); allsvc=set()
for r in uniq:
    if r[2] in ('Scenario MCQ','Short Answer'):
        pool[r[0]].add(clean(r[9])); allsvc.add(clean(r[9]))
        for o in r[4:8]:
            if o: allsvc.add(clean(o))
STEMS = [
 "Which AWS service is best described as follows? {d}",
 "A team needs this capability: {d} Which AWS service should they choose?",
 "Which service most directly provides this? {d}",
 "Your organisation requires the following. Which AWS service addresses it? {d}",
]
out=[]; counts=collections.Counter()
for i,r in enumerate(uniq):
    fam,qn,typ,q,A,B,C,D,cor,ans,rat = r[:11]
    opts=[clean(x) for x in (A,B,C,D) if x]
    ans=clean(ans)
    if typ in ('Scenario MCQ','Short Answer'):
        svc, desc = [x.strip() for x in clean(rat).split(': ',1)]
        desc = cap(desc)
        if typ=='Scenario MCQ':
            kind='Scenario'; q2=STEMS[i%4].format(d=desc)
        else:
            kind='Service match'
            q2=("Name the AWS service whose main role is this. " if i%2 else "Which AWS service is associated with this function? ")+desc
            others=[s for s in pool[fam] if s!=ans]; random.shuffle(others)
            extra=[s for s in allsvc if s!=ans and s not in others]; random.shuffle(extra)
            opts=([ans]+(others+extra)[:3]); 
        out.append(dict(f=fam,k=kind,q=q2,o=opts,a=opts.index(ans),r=f"{svc}: {desc}"))
    elif typ=='Purpose MCQ':
        m=re.search(r'purpose of (.+)\?$',q) or re.search(r'describes (.+)\?$',q) or re.search(r'would (.+) most commonly',q)
        svc=clean(m.group(1)); desc=cap(ans)
        out.append(dict(f=fam,k='Purpose',q=clean(q),o=[cap(x) for x in opts],a=[cap(x) for x in opts].index(desc),r=f"{svc}: {desc}"))
    else: # True / False
        m=re.match(r'True or False: (.+?) is primarily used as follows — (.+)$',clean(q))
        svc,st=m.group(1),m.group(2)
        is_true = clean(ans)=='True'
        rr=clean(rat)
        if is_true: rr=re.sub(r'^Correct\.\s*','',rr)
        else: rr=re.sub(r'^False\.\s*','',rr)
        out.append(dict(f=fam,k='True / False',q=f"True or False: {svc} is primarily used as follows. {st}",o=['True','False'],a=0 if is_true else 1,r=rr))
    counts[out[-1]['k']]+=1
    assert 0<=out[-1]['a']<len(out[-1]['o']) and len(set(out[-1]['o']))==len(out[-1]['o']), out[-1]
famlist=[dict(name=f, group='service', services=fam_services.get(f), n=sum(1 for x in out if x['f']==f)) for f in fams]

# ---- Exam domain workbooks (1, 2, 4): original MCQs, used as-is ----
groups=[dict(id='d1',title='Exam Domain 1: cloud concepts',file='data/domain1-question-bank.xlsx'),
        dict(id='d2',title='Exam Domain 2: security and compliance',file='data/domain2-question-bank.xlsx'),
        dict(id='service',title='Exam Domain 3: cloud technology and services (service families)'),
        dict(id='d4',title='Exam Domain 4: billing, pricing and support',file='data/domain4-question-bank.xlsx')]
for g in groups:
    if 'file' not in g: continue
    wbd = openpyxl.load_workbook(g['file'])
    focus = {r[0]: r[2] for r in wbd['Overview'].iter_rows(values_only=True) if r[0] and r[2] and str(r[0])[:2]==g['id'][1]+'.'}
    sh = [w for w in wbd if w.title not in ('Overview','Learner Quiz')][0]
    rowsd = [r for r in sh.iter_rows(min_row=2, values_only=True) if r[0]]
    for r in rowsd:
        topic,qn,typ,q,A,B,C,D,cor,ans,rat = r[:11]
        opts=[clean(x) for x in (A,B,C,D)]
        a_='ABCD'.index(cor); assert opts[a_]==clean(ans) and len(set(opts))==4, r
        out.append(dict(f=topic,g=g['id'],k='Scenario' if typ.startswith('Scenario') else 'Concept',q=clean(q),o=opts,a=a_,r=clean(rat)))
    for t in dict.fromkeys(r[0] for r in rowsd):
        famlist.append(dict(name=t, group=g['id'], focus=focus.get(t,''), n=sum(1 for x in out if x['f']==t)))
    print(g['id'], len(rowsd), file=sys.stderr)
for g in groups: g.pop('file',None)
for g in groups: g['l']='std'

# ---- Advanced level: targeted-distractor questions, with a note on why each wrong option tempts ----
# Source: the combined 200-question bank (sheet "All Questions"), weighted to the exam domain percentages.
# Advanced questions that were moved to a different task since they were first released. Keeping the old task here
# lets the page carry learners' saved progress across (progress ids include the task). Format: {"question text": "old task"}.
try: prev = json.load(open('data/moved_questions.json'))
except Exception: prev = {}
wba = openpyxl.load_workbook('data/advanced-question-bank.xlsx')
wsa = wba['All Questions']
hdra = list(next(wsa.iter_rows(max_row=1, values_only=True)))
rows_adv = [dict(zip(hdra, r)) for r in wsa.iter_rows(min_row=2, values_only=True) if r[0]]
advtitles = {'1':'Domain 1: cloud concepts','2':'Domain 2: security and compliance','3':'Domain 3: cloud technology and services','4':'Domain 4: billing, pricing and support'}
def tasknum(t): return tuple(int(x) for x in str(t).split(' ',1)[0].split('.'))
moved = 0
for dn in '1234':
    gid = 'a'+dn
    rsa = sorted([r for r in rows_adv if str(r['Domain']).split(' ')[1]==dn], key=lambda r: tasknum(r['Task']))
    for r in rsa:
        task=clean(r['Task']); q=r['Question']; opts=[clean(r[k]) for k in ('Option A','Option B','Option C','Option D')]
        a_='ABCD'.index(r['Correct Option']); assert opts[a_]==clean(r['Correct Answer']) and len(set(opts))==4 and all(opts), r
        notes=[]
        for part in clean(r['Why the distractors are tempting']).split(' | '):
            o=[x for x in opts if part.startswith(x+': ')]
            assert len(o)==1, (r['Q#'],part)
            notes.append(dict(o=o[0], t=part[len(o[0])+2:]))
        assert len(notes)==3 and opts[a_] not in [n['o'] for n in notes], r['Q#']
        item=dict(f=task,g=gid,l='adv',k='Challenge',q=clean(q),o=opts,a=a_,r=clean(r['Rationale']),x=notes)
        if prev.get(item['q']) not in (None, task):
            item['ot']=prev[item['q']]; moved+=1
        out.append(item)
    for t in dict.fromkeys(clean(r['Task']) for r in rsa):
        famlist.append(dict(name=t, group=gid, n=sum(1 for x in out if x['f']==t and x.get('l')=='adv')))
    groups.append(dict(id=gid,title=advtitles[dn],l='adv'))
    print(gid, len(rsa), file=sys.stderr)

# Repeated stems (same topic, same wording, different options) need their own progress record: number the repeats.
_seen = collections.Counter()
for x in out:
    k = (x.get('l','std'), x['f'], x['q']); _seen[k] += 1
    if _seen[k] > 1: x['v'] = _seen[k]
print('repeated stems given their own id:', sum(1 for x in out if x.get('v')), file=sys.stderr)
print('advanced questions moved between tasks:', moved, file=sys.stderr)
json.dump(dict(groups=groups, families=famlist, questions=out), open('public/questions.json','w'), ensure_ascii=False, separators=(',',':'))
print(len(out), counts, file=sys.stderr)
for x in out[:2]+out[2:8:2]: print(json.dumps(x,ensure_ascii=False), file=sys.stderr)
print([ (f['name'],f.get('services'),f['n']) for f in famlist], file=sys.stderr)
