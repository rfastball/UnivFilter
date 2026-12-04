"""큰 조건 배열에서 자기 값이 있는데도 숨는 행: '정렬 후 이진 탐색' 가설을 Windows 비교 함수로 흉내 내 맞춰 본다.
usage: fit.py <texteq dir> <universe name>"""
import csv, sys, os, ctypes, functools, collections
src, name = sys.argv[1], sys.argv[2]
k32 = ctypes.WinDLL('kernel32', use_last_error=True)
k32.CompareStringEx.argtypes = [ctypes.c_wchar_p, ctypes.c_uint, ctypes.c_wchar_p, ctypes.c_int, ctypes.c_wchar_p, ctypes.c_int,
                                ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p]
k32.CompareStringOrdinal.argtypes = [ctypes.c_wchar_p, ctypes.c_int, ctypes.c_wchar_p, ctypes.c_int, ctypes.c_int]
k32.LCMapStringEx.argtypes = [ctypes.c_wchar_p, ctypes.c_uint, ctypes.c_wchar_p, ctypes.c_int, ctypes.c_void_p, ctypes.c_int,
                              ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p]
IGNORECASE, IGNOREKANA, IGNOREWIDTH, STRINGSORT, LINGCASE = 1, 0x10000, 0x20000, 0x1000, 0x10
SORTKEY, UPPER = 0x400, 0x200


def u16len(s):
    return len(s.encode('utf-16-le')) // 2


def cmp_ex(flags):
    def f(a, b):
        return k32.CompareStringEx(None, flags, a, u16len(a), b, u16len(b), None, None, None) - 2
    return f


def cmp_ord(a, b):
    return k32.CompareStringOrdinal(a, u16len(a), b, u16len(b), 1) - 2


def sortkey(flags):
    buf = ctypes.create_string_buffer(4096)

    @functools.lru_cache(maxsize=None)
    def f(s):
        n = k32.LCMapStringEx(None, SORTKEY | flags, s, u16len(s), buf, 4096, None, None, None)
        return buf.raw[:n]
    return f


def upper(s):
    out = ctypes.create_unicode_buffer(len(s) * 2 + 8)
    n = k32.LCMapStringEx(None, UPPER, s, u16len(s), ctypes.cast(out, ctypes.c_void_p), len(s) * 2 + 8, None, None, None)
    return out.value[:n]


rows = list(csv.DictReader(open(os.path.join(src, name + '.csv'), encoding='cp949')))
n = len(rows)
txt = [None] * (n + 1); sk = [0] * (n + 1); flag = [0] * (n + 1); xl = [0] * (n + 1); xln = [0] * (n + 1)
for r in rows:
    i = int(r['i'])
    txt[i] = ''.join(chr(int(x, 16)) for x in r['cps'].split())
    sk[i] = int(r['sk']); flag[i] = int(r['flag']); xl[i] = int(r['xl']); xln[i] = int(r['xlN'])
skn = collections.Counter(sk[1:])
reps = sorted(set(sk[1:]))
gid = {r: g + 1 for g, r in enumerate(reps)}
# 직접 필터로는 정상(정렬 키 묶음 그대로)인 행만 '유령' 후보로 본다
clean = [False] * (n + 1)
for i in range(1, n + 1):
    f = flag[i]
    clean[i] = (not f & 3) or (bool(f & 4) and xln[i] == skn[sk[i]] and xl[i] == sk[i])
rounds = list(csv.DictReader(open(os.path.join(src, name + '_rounds.csv'), encoding='cp949')))
filters = []
for r in rounds:
    b, sel, g0, g1 = int(r['bit']), int(r['sel']), int(r['gFrom']), int(r['gTo'])
    crit = [reps[g - 1] for g in range(g0, g1 + 1) if ((g >> b) & 1) == sel]
    missed = [int(x) for x in r['missed'].split()] if r['missed'] else []
    ghosts = [i for i in missed if clean[i]]
    filters.append((b, sel, crit, ghosts))
tot = sum(len(f[3]) for f in filters)
print(name, '필터', len(filters), '유령(직접 필터로는 정상인데 숨은 행) 연인원', tot,
      '서로 다른 행', len({i for f in filters for i in f[3]}))
for b, sel, crit, ghosts in filters:
    if ghosts:
        print(f'  bit {b} sel {sel} 조건 {len(crit)}: ' + ' '.join('[' + ' '.join(format(ord(c), "X") for c in txt[i]) + ']' for i in ghosts[:8]))


def simulate(sort_cmp, find_cmp, label, variant='classic'):
    """조건을 sort_cmp로 정렬하고 find_cmp로 이진 탐색했을 때 못 찾는 조건 대표를 예측한다."""
    pred_total = hit = 0
    actual_total = 0
    for b, sel, crit, ghosts in filters:
        if isinstance(sort_cmp, tuple):          # ('key', keyfunc)
            arr = sorted([txt[i] for i in crit] + ['zzq1', 'zzq2'], key=sort_cmp[1])
        else:
            arr = sorted([txt[i] for i in crit] + ['zzq1', 'zzq2'], key=functools.cmp_to_key(sort_cmp))
        gset = set(ghosts)
        pred = set()
        for i in crit:
            t = txt[i]
            lo, hi = 0, len(arr) - 1
            found = False
            while lo <= hi:
                mid = (lo + hi) // 2
                c = find_cmp(t, arr[mid])
                if c == 0:
                    found = True; break
                if c < 0:
                    hi = mid - 1
                else:
                    lo = mid + 1
            if not found:
                pred.add(i)
        # 대표가 못 찾아지면 그 묶음의 행이 숨는다고 본다(여기서는 대표 행만 비교)
        actual = {i for i in gset if sk[i] == i}
        pred_total += len(pred); actual_total += len(actual); hit += len(pred & actual)
    print(f'{label}: 예측 {pred_total}, 실제(대표 행) {actual_total}, 겹침 {hit}', flush=True)


if tot:
    ic = IGNORECASE
    sk_ic = sortkey(ic)
    cands = {
        'CompareStringEx IGNORECASE': cmp_ex(ic),
        'CompareStringEx IGNORECASE|STRINGSORT': cmp_ex(ic | STRINGSORT),
        'CompareStringEx 0': cmp_ex(0),
        'CompareStringEx vbText(0x30001)': cmp_ex(ic | IGNOREKANA | IGNOREWIDTH),
        'CompareStringOrdinal(ignoreCase)': cmp_ord,
    }
    filters = [f for f in filters if f[3]][:4]
    print('유령이 나온 필터', len(filters), '개만 흉내 낸다', flush=True)
    for a_name, a in cands.items():
        simulate(a, a, f'정렬과 탐색 모두 {a_name}')
    for b_name, bb in cands.items():
        simulate(('key', sk_ic), bb, f'정렬 sortkey(IGNORECASE) / 탐색 {b_name}')
