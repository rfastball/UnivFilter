"""texteq CSV -> 4자 대조 집계. usage: analyze.py <texteq dir> <out dir>"""
import csv, sys, os, collections

src, outdir = sys.argv[1], sys.argv[2]


def load(name):
    rows = list(csv.DictReader(open(os.path.join(src, name + '.csv'), encoding='cp949')))
    an = list(csv.DictReader(open(os.path.join(src, name + '_anom.csv'), encoding='cp949')))
    n = len(rows)
    par = list(range(n + 1))

    def find(x):
        while par[x] != x:
            par[x] = par[par[x]]
            x = par[x]
        return x

    def union(a, b):
        a, b = find(a), find(b)
        if a != b:
            par[max(a, b)] = min(a, b)

    flag = [0] * (n + 1)
    lab = {k: [0] * (n + 1) for k in ('sk', 'sc', 'dc')}
    cps = [''] * (n + 1)
    for r in rows:
        i = int(r['i'])
        flag[i] = int(r['flag'])
        cps[i] = r['cps']
        for k in lab:
            lab[k][i] = int(r[k])
        x = int(r['xl'])
        if x > 0:
            union(i, x)
    asym = 0
    for r in an:
        i = int(r['i'])
        for j in r['visible'].split():
            union(i, int(j))
    xl = [find(i) for i in range(n + 1)]
    return n, flag, cps, xl, lab


def minority(ok, key, other):
    """key 묶음마다 other 라벨이 가장 많은 쪽을 본류로 보고, 본류가 아닌 행을 돌려준다."""
    cnt = collections.defaultdict(collections.Counter)
    for i in ok:
        cnt[key[i]][other[i]] += 1
    main = {k: max(c.items(), key=lambda kv: (kv[1], -kv[0]))[0] for k, c in cnt.items()}
    return {i for i in ok if other[i] != main[key[i]]}


def relate(n, flag, xl, lab):
    """행마다: 비교 X가 엑셀보다 깐깐(엑셀 묶음을 X가 가름)/느슨(X 묶음을 엑셀이 가름)한지. 갈라져 나온 쪽 행만 센다."""
    res = {}
    ok = [i for i in range(1, n + 1) if not flag[i] & 24]   # 미확정/빈칸 제외
    for k, x in lab.items():
        res[k] = (minority(ok, xl, x), minority(ok, x, xl))
    res['sc_dc'] = minority(ok, lab['sc'], lab['dc']) | minority(ok, lab['dc'], lab['sc'])
    return res, len(ok)


def ranges(cs):
    cs = sorted(set(cs))
    out, a, b = [], None, None
    for x in cs:
        if a is None:
            a = b = x
        elif x == b + 1:
            b = x
        else:
            out.append((a, b)); a = b = x
    if a is not None:
        out.append((a, b))
    return out


def fmt(rs, cap=40):
    t = ' '.join(f'{a:04X}' if a == b else f'{a:04X}-{b:04X}' for a, b in rs[:cap])
    return t + (f' ...(+{len(rs) - cap})' if len(rs) > cap else '')


NAMES = {'sk': '정렬 키', 'sc': 'StrComp', 'dc': '텍스트 Dictionary'}
POS = {'bmp_alone': 0, 'bmp_front': 0, 'bmp_mid': 1, 'bmp_back': 2}
bmp = {}   # name -> (cp -> row)
report = []
harm = collections.defaultdict(set)   # 비교 -> 엔진이 깐깐한 글자(어느 위치든)
loose = collections.defaultdict(set)
diff_scdc = set()
data = {}
for name in ['bmp_alone', 'bmp_front', 'bmp_mid', 'bmp_back', 'decomp', 'plane1_mid', 'plane2_mid', 'plane3_mid',
             'plane14_mid', 'pairs_mixed', 'pairs_wide', 'practical']:
    if not os.path.exists(os.path.join(src, name + '.csv')):
        continue
    n, flag, cps, xl, lab = load(name)
    res, nok = relate(n, flag, xl, lab)
    data[name] = (n, flag, cps, xl, lab, res)
    line = f'{name}: 문자열 {n}, 판정 {nok}'
    for k in ('sk', 'sc', 'dc'):
        s, l = res[k]
        line += f' | {NAMES[k]}: 엑셀보다 깐깐 {len(s)}, 느슨 {len(l)}'
    line += f' | StrComp와 Dictionary가 다름 {len(res["sc_dc"])}'
    report.append(line)
    if name in POS:
        def cp_of(i):
            p = cps[i].split()
            if name == 'bmp_alone':
                return int(p[0], 16) if len(p) == 1 else None
            if len(p) != 3:
                return None
            return int(p[POS[name]], 16)
        m = {}
        for i in range(1, n + 1):
            c = cp_of(i)
            if c is not None:
                m[c] = i
        bmp[name] = m
        for k in ('sk', 'sc', 'dc'):
            s, l = res[k]
            inv = {i: c for c, i in m.items()}
            harm[k] |= {inv[i] for i in s if i in inv}
            loose[k] |= {inv[i] for i in l if i in inv}
            report.append(f'   {NAMES[k]} 깐깐: {fmt(ranges(inv[i] for i in s if i in inv), 25)}')
        inv = {i: c for c, i in m.items()}
        diff_scdc |= {inv[i] for i in res['sc_dc'] if i in inv}

report.append('')
allcp = set()
for m in bmp.values():
    allcp |= set(m)
for k in ('sk', 'sc', 'dc'):
    report.append(f'BMP 네 위치 합산 - {NAMES[k]}가 엑셀보다 깐깐한 글자 {len(harm[k])}, 느슨한 글자 {len(loose[k])}')
report.append(f'BMP 네 위치 합산 - StrComp와 Dictionary가 서로 다른 글자 {len(diff_scdc)}')
exact = allcp - harm['sc'] - harm['dc'] - loose['sc'] - loose['dc']
nostrict = allcp - harm['sc'] - harm['dc']
report.append(f'BMP {len(allcp)}자 중 엔진 두 비교가 엑셀과 완전히 같은 글자 {len(exact)}, 엑셀보다 깐깐하지 않은 글자 {len(nostrict)}')


def blocks(cs):
    b = collections.Counter()
    for c in cs:
        if 0xAC00 <= c <= 0xD7A3: b['한글 음절'] += 1
        elif 0x4E00 <= c <= 0x9FFF: b['한자(4E00-9FFF)'] += 1
        elif 0x3400 <= c <= 0x4DBF: b['한자 확장A'] += 1
        elif 0xF900 <= c <= 0xFAFF: b['호환 한자'] += 1
        elif 0x20 <= c <= 0x7E: b['ASCII'] += 1
        elif 0x1100 <= c <= 0x11FF or 0xA960 <= c <= 0xA97F or 0xD7B0 <= c <= 0xD7FF: b['조합용 한글 낱자'] += 1
        elif 0x3130 <= c <= 0x318F: b['호환 낱자'] += 1
        elif 0xFF00 <= c <= 0xFFEF: b['전각/반각'] += 1
        elif 0x3040 <= c <= 0x30FF: b['가나'] += 1
        elif 0xE000 <= c <= 0xF8FF: b['사용자 정의 영역'] += 1
        elif 0x2000 <= c <= 0x2BFF: b['기호(2000-2BFF)'] += 1
        elif 0x3000 <= c <= 0x33FF: b['CJK 기호/호환'] += 1
        else: b['그 밖'] += 1
    return ', '.join(f'{k} {v}' for k, v in b.most_common())


for k in ('sc', 'dc', 'sk'):
    report.append(f'{NAMES[k]} 깐깐한 글자 분포: {blocks(harm[k])}')
    report.append(f'   범위: {fmt(ranges(harm[k]), 60)}')
for k in ('sc', 'dc'):
    report.append(f'{NAMES[k]} 느슨한 글자 분포: {blocks(loose[k])}')
report.append(f'StrComp와 Dictionary가 다른 글자 분포: {blocks(diff_scdc)}')
report.append(f'   범위: {fmt(ranges(diff_scdc), 60)}')

# 글자별 4자 대조표: 네 비교 모두에서 혼자인 글자는 뺀다
os.makedirs(outdir, exist_ok=True)
with open(os.path.join(outdir, 'texteq_bmp_4way.csv'), 'w', newline='', encoding='ascii') as f:
    w = csv.writer(f)
    w.writerow(['cp', 'pos', 'excel', 'sortkey', 'strcomp', 'dict', 'flag'])
    kept = 0
    for name, pos in (('bmp_alone', 'alone'), ('bmp_front', 'front'), ('bmp_mid', 'mid'), ('bmp_back', 'back')):
        if name not in data:
            continue
        n, flag, cps, xl, lab, res = data[name]
        for c in sorted(bmp[name]):
            i = bmp[name][c]
            reps = [xl[i], lab['sk'][i], lab['sc'][i], lab['dc'][i]]
            sizes_one = all(r == i for r in reps)
            if sizes_one and not flag[i]:
                # 대표가 자기 자신이어도 뒤 행이 합류할 수 있다: 아래에서 다시 본다
                continue
            w.writerow([f'{c:04X}', pos] + [cps[r] if r else '' for r in reps] + [flag[i]])
            kept += 1
report.append(f'texteq_bmp_4way.csv: {kept}행')
open(os.path.join(outdir, 'summary.txt'), 'w', encoding='utf-8').write('\n'.join(report) + '\n')
print('\n'.join(report))
