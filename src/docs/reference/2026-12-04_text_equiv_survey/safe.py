"""엑셀을 기준으로 '안전 글자 집합'을 욕심쟁이로 만든다. usage: safe.py <texteq dir> <out dir>
안전(S2): 집합 안 글자끼리는 StrComp 묶음 == Dictionary 묶음이고, 엑셀이 같다고 보는 것을 엔진이 다르다고 보지 않는다.
완전(S1): 거기에 더해 엔진이 같다고 보는 것을 엑셀도 같다고 본다.
"""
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
    cps = [None] * (n + 1)
    for r in rows:
        i = int(r['i'])
        flag[i] = int(r['flag'])
        cps[i] = tuple(int(x, 16) for x in r['cps'].split())
        for k in lab:
            lab[k][i] = int(r[k])
        x = int(r['xl'])
        if x > 0:
            union(i, x)
    for r in an:
        i = int(r['i'])
        for j in r['visible'].split():
            union(i, int(j))
    xl = [find(i) for i in range(n + 1)]
    return n, flag, cps, xl, lab


POS = {'bmp_alone': None, 'bmp_front': 0, 'bmp_mid': 1, 'bmp_back': 2}
uni = {}
for name in POS:
    n, flag, cps, xl, lab = load(name)
    m = {}
    for i in range(1, n + 1):
        p = cps[i]
        if flag[i] & (8 | 16 | 32):
            continue
        if name == 'bmp_alone':
            if len(p) == 1:
                m[p[0]] = i
        elif len(p) == 3:
            m[p[POS[name]]] = i
        elif p == (0x61, 0x62):
            m[-1] = i            # 기준 "ab"
    uni[name] = (m, xl, lab)

order = []
seen = set()


def add(a, b=None):
    for c in range(a, (b or a) + 1):
        if c not in seen and not 0xD800 <= c <= 0xDFFF:
            seen.add(c); order.append(c)


add(0x21, 0x7E); add(0xAC00, 0xD7A3); add(0x4E00, 0x9FFF); add(0x3131, 0x318E)
add(0xA0, 0xFF); add(0x2000, 0x2BFF); add(0x3000, 0x33FF); add(0xFF01, 0xFFEF); add(0x3400, 0x4DBF); add(0xF900, 0xFAFF)
add(1, 0xFFFF)


def greedy(exact):
    acc = set()
    maps = {name: {k: collections.defaultdict(set) for k in ('xl', 'sc', 'dc')} for name in uni}
    why = {}

    def labels(name, c):
        m, xl, lab = uni[name]
        i = m.get(c)
        if i is None:
            return None
        return xl[i], lab['sc'][i], lab['dc'][i]

    def accept(c):
        for name in uni:
            l = labels(name, c)
            if l:
                for k, v in zip(('xl', 'sc', 'dc'), l):
                    maps[name][k][v].add(c)
        acc.add(c)

    accept(-1)
    for c in order:
        if c == 0x20:
            why[c] = '앞뒤 공백(엔진이 따로 다듬음)'
            continue
        bad = None
        for name in uni:
            l = labels(name, c)
            if l is None:
                continue
            X, S, D = (maps[name]['xl'][l[0]], maps[name]['sc'][l[1]], maps[name]['dc'][l[2]])
            if S != D:
                bad = ('StrComp와 Dictionary가 다름', name, (S ^ D))
            elif not X <= S:
                bad = ('엔진이 엑셀보다 깐깐', name, X - S)
            elif exact and not S <= X:
                bad = ('엔진이 엑셀보다 느슨', name, S - X)
            if bad:
                break
        if bad:
            why[c] = bad
        else:
            accept(c)
    acc.discard(-1)
    return acc, why


def ranges(cs):
    cs = sorted(cs)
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


def block(c):
    if 0xAC00 <= c <= 0xD7A3: return '한글 음절'
    if 0x4E00 <= c <= 0x9FFF: return '한자(4E00-9FFF)'
    if 0x3400 <= c <= 0x4DBF: return '한자 확장A'
    if 0xF900 <= c <= 0xFAFF: return '호환 한자'
    if 0x20 <= c <= 0x7E: return 'ASCII'
    if 0x1100 <= c <= 0x11FF or 0xA960 <= c <= 0xA97F or 0xD7B0 <= c <= 0xD7FF: return '조합용 한글 낱자'
    if 0x3130 <= c <= 0x318F: return '호환 낱자'
    if 0xFF00 <= c <= 0xFFEF: return '전각/반각'
    if 0x3040 <= c <= 0x30FF: return '가나'
    if 0xE000 <= c <= 0xF8FF: return '사용자 정의 영역'
    if 0x2000 <= c <= 0x2BFF: return '기호(2000-2BFF)'
    if 0x3000 <= c <= 0x33FF: return 'CJK 기호/호환'
    if 0xA0 <= c <= 0xFF: return 'Latin-1'
    return '그 밖'


out = []
res = {}
kl = {int(r['cp'], 16): (int(r['uw']), int(r['dw'])) for r in csv.DictReader(open(os.path.join(src, 'keylen.csv'), encoding='cp949'))}
dw0 = kl[0x63][1]
for exact in (False, True):
    acc, why = greedy(exact)
    # 정렬 키로 걸러 내는 두 부류(글자 하나만 놓고는 드러나지 않는다):
    #  - 1차 가중치가 4바이트 이상: 여러 글자로 풀리는 글자(예: U+338F = kg, U+00DF = ss)
    #  - 1차 가중치가 0이고 발음 구별 부호 가중치만 있는 글자: 앞 글자에 붙는 결합 부호(예: A + U+0300 = U+00C0)
    for c in sorted(acc):
        u, d = kl[c]
        if u >= 4:
            acc.discard(c); why[c] = '여러 글자로 풀림(정렬 키 4바이트 이상)'
        elif u == 0 and d > dw0:
            acc.discard(c); why[c] = '결합 부호(정렬 키 1차 0바이트)'
    res[exact] = (acc, why)
    title = '완전(엑셀과 같음)' if exact else '안전(엔진이 깐깐하지 않고 두 비교가 일치)'
    out.append(f'== {title}: {len(acc)}자 / {len(order)}자')
    tot = collections.Counter(block(c) for c in order)
    got = collections.Counter(block(c) for c in acc)
    out.append('  ' + ', '.join(f'{k} {got[k]}/{tot[k]}' for k in tot))
    rs = ranges(acc)
    out.append(f'  범위 {len(rs)}개. 큰 것: ' + ' '.join(
        f'{a:04X}-{b:04X}({b - a + 1})' for a, b in sorted(rs, key=lambda r: r[0] - r[1])[:15]))
    wc = collections.Counter(w[0] if isinstance(w, tuple) else w for w in why.values())
    out.append('  탈락 사유: ' + ', '.join(f'{k} {v}' for k, v in wc.most_common()))
    for reason in ('여러 글자로 풀림(정렬 키 4바이트 이상)', '결합 부호(정렬 키 1차 0바이트)'):
        cs = [c for c, w in why.items() if w == reason]
        out.append(f'  {reason}: ' + ', '.join(f'{k} {v}' for k, v in collections.Counter(block(c) for c in cs).most_common()))
    for blk in ('ASCII', '한글 음절', '한자(4E00-9FFF)', '호환 낱자', 'Latin-1', 'CJK 기호/호환', '전각/반각'):
        ex = [(c, w) for c, w in why.items() if block(c) == blk][:14]
        if ex:
            out.append(f'  {blk} 탈락 예: ' + '; '.join(
                f'{c:04X}({w[0][:9]}.. {w[1][4:]} 상대 {",".join(format(x, "04X") if x >= 0 else "ab" for x in sorted(w[2])[:3])})'
                if isinstance(w, tuple) else f'{c:04X}({w})' for c, w in ex))

os.makedirs(outdir, exist_ok=True)
acc, why = res[False]
accx, _ = res[True]
with open(os.path.join(outdir, 'texteq_safe_ranges.csv'), 'w', newline='', encoding='ascii') as f:
    w = csv.writer(f)
    w.writerow(['from', 'to', 'count', 'kind'])
    for a, b in ranges(acc):
        w.writerow([f'{a:04X}', f'{b:04X}', b - a + 1, 'safe'])
open(os.path.join(outdir, 'safe_set.txt'), 'w').write(' '.join(format(c, 'X') for c in sorted(acc)))
open(os.path.join(outdir, 'exact_set.txt'), 'w').write(' '.join(format(c, 'X') for c in sorted(accx)))

# 두 글자 조합에서 검증: 안전 글자만으로 된 문자열끼리 조건이 지켜지는가
for name in ('pairs_mixed', 'pairs_wide', 'decomp'):
    if not os.path.exists(os.path.join(src, name + '.csv')):
        continue
    n, flag, cps, xl, lab = load(name)
    for label, S in (('안전', acc), ('완전', accx)):
        rows = [i for i in range(1, n + 1) if not flag[i] & 24 and all(c in S for c in cps[i][1:-1])]
        a = collections.defaultdict(set); b = collections.defaultdict(set); d = collections.defaultdict(set)
        e = collections.defaultdict(set)
        for i in rows:
            a[xl[i]].add(lab['sc'][i]); b[lab['sc'][i]].add(lab['dc'][i]); d[lab['dc'][i]].add(lab['sc'][i])
            e[lab['sc'][i]].add(xl[i])
        strict = [i for i in rows if len(a[xl[i]]) > 1]
        incons = [i for i in rows if len(b[lab['sc'][i]]) > 1 or len(d[lab['dc'][i]]) > 1]
        loose = [i for i in rows if len(e[lab['sc'][i]]) > 1]
        out.append(f'{name} / {label} 글자만으로 된 문자열 {len(rows)}개: 엔진이 깐깐 {len(strict)}, '
                   f'StrComp와 Dictionary 불일치 {len(incons)}, 엔진이 느슨 {len(loose)}')
        for i in (strict + incons)[:8]:
            out.append('    ' + ' '.join(format(c, '04X') for c in cps[i]) + f' flag {flag[i]}')
print('\n'.join(out))
open(os.path.join(outdir, 'safe_summary.txt'), 'w', encoding='utf-8').write('\n'.join(out) + '\n')
